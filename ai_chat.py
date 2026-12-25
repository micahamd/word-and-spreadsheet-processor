"""
AI Chat Module for MarkItDown Notepad

Provides AI chatbot functionality with support for multiple LLM providers.
Includes OpenAI Responses, Codex CLI, Anthropic Claude, Gemini, DeepSeek, Ollama and CLI providers.
"""

import inspect
import json
import os
import re
import shlex
import codecs
import base64
import hashlib
import sys
import shutil
import tempfile
import subprocess
import threading
import queue
import time
import difflib
import webbrowser
import urllib.request
import urllib.error
from urllib.parse import urlparse
from contextlib import contextmanager
from functools import lru_cache
from pathlib import Path
from datetime import datetime
from typing import List, Dict, Any, Optional, Callable, Iterator, Tuple
from dataclasses import dataclass, field, asdict
from abc import ABC, abstractmethod
import uuid
try:
    import tkinter as tk
    from tkinter import ttk, messagebox, scrolledtext, filedialog, font, simpledialog
    TKINTER_AVAILABLE = True
except ImportError:
    tk = None
    ttk = None
    messagebox = None
    scrolledtext = None
    filedialog = None
    font = None
    simpledialog = None
    TKINTER_AVAILABLE = False

_TK_TOPLEVEL_BASE = tk.Toplevel if TKINTER_AVAILABLE else object
_TK_FRAME_BASE = tk.Frame if TKINTER_AVAILABLE else object

# Try to import PIL for image handling
try:
    from PIL import Image
    PIL_AVAILABLE = True
    try:
        from PIL import ImageTk
    except ImportError:
        ImageTk = None
    try:
        from PIL import ImageGrab
    except ImportError:
        ImageGrab = None
except ImportError:
    Image = None
    ImageTk = None
    ImageGrab = None
    PIL_AVAILABLE = False

# Avoid importing every provider's generated SDK on desktop startup.
from importlib import import_module
from importlib.util import find_spec


def _available(name):
    try:
        return find_spec(name) is not None
    except ModuleNotFoundError:
        return False


ANTHROPIC_AVAILABLE = _available("anthropic")
GEMINI_AVAILABLE = _available("google.genai")
OLLAMA_AVAILABLE = _available("ollama")
OPENAI_AVAILABLE = _available("openai")


# Import requests for Ollama connectivity check
try:
    import requests
    REQUESTS_AVAILABLE = True
except ImportError:
    REQUESTS_AVAILABLE = False

# Import local TTS dictation manager
try:
    from tts_manager import get_tts_manager, DictationPropertiesDialog, REVERB_TTS_AVAILABLE
    TTS_AVAILABLE = True
except ImportError:
    get_tts_manager = None
    DictationPropertiesDialog = None
    REVERB_TTS_AVAILABLE = False
    TTS_AVAILABLE = False


# =============================================================================
# Font Detection Utilities
# =============================================================================

def get_available_fonts():
    """Get list of available system fonts for tkinter"""
    if not TKINTER_AVAILABLE or font is None:
        return []
    try:
        return sorted(font.families())
    except Exception:
        return []

def select_best_font(preferred_fonts, fallback="TkDefaultFont"):
    """Select the first available font from a list of preferences"""
    available = get_available_fonts()
    if not available:  # If no fonts available, return fallback
        return fallback
    
    available_lower = [f.lower() for f in available]
    
    for font_name in preferred_fonts:
        if font_name.lower() in available_lower:
            idx = available_lower.index(font_name.lower())
            return available[idx]
    
    return fallback


# =============================================================================
# Security Utilities: Safe URL Handling, Shell-Free CLI & DPAPI Secret Storage
# =============================================================================

_SHELL_META_RE = re.compile(r'[&|;<>`$\r\n]')
_SECRET_KEYS = ('api_key', 'gemini_api_key', 'deepseek_api_key', 'openai_api_key')
_DPAPI_PREFIX = 'dpapi:'


def _safe_open_url(url: str) -> bool:
    """Open *url* in the default browser only if it uses a safe http, https, or mailto scheme."""
    if not url or not isinstance(url, str):
        return False
    u = url.strip()
    try:
        parsed = urlparse(u)
    except Exception:
        return False
    scheme = (parsed.scheme or '').lower()
    if scheme in ('http', 'https') and parsed.netloc:
        try:
            webbrowser.open(u)
            return True
        except Exception:
            return False
    if scheme == 'mailto' and (parsed.path or parsed.netloc):
        try:
            webbrowser.open(u)
            return True
        except Exception:
            return False
    return False


def _restrict_file_permissions(path: Path, is_dir: bool = False) -> None:
    """Best-effort restriction of local credential/history/session files to owner access."""
    try:
        if path and Path(path).exists():
            os.chmod(path, 0o700 if is_dir else 0o600)
    except Exception:
        pass


def _dpapi_protect(plaintext: str) -> str:
    """Protect a secret string using Windows DPAPI (CryptProtectData), returning base64 with prefix."""
    if not plaintext:
        return ''
    if plaintext.startswith(_DPAPI_PREFIX):
        return plaintext
    if sys.platform != 'win32':
        return plaintext
    try:
        import ctypes
        from ctypes import wintypes

        class _DATA_BLOB(ctypes.Structure):
            _fields_ = [
                ('cbData', wintypes.DWORD),
                ('pbData', ctypes.POINTER(ctypes.c_ubyte)),
            ]

        crypt32 = ctypes.WinDLL('crypt32', use_last_error=True)
        kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)

        crypt32.CryptProtectData.argtypes = [
            ctypes.POINTER(_DATA_BLOB), wintypes.LPCWSTR, ctypes.c_void_p,
            ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(_DATA_BLOB)
        ]
        crypt32.CryptProtectData.restype = wintypes.BOOL
        kernel32.LocalFree.argtypes = [ctypes.c_void_p]
        kernel32.LocalFree.restype = ctypes.c_void_p

        raw = plaintext.encode('utf-8')
        buf = (ctypes.c_ubyte * len(raw)).from_buffer_copy(raw)
        blob_in = _DATA_BLOB(len(raw), buf)
        blob_out = _DATA_BLOB()
        CRYPTPROTECT_UI_FORBIDDEN = 0x01
        if not crypt32.CryptProtectData(
            ctypes.byref(blob_in), 'MarkItDownNotepadSecret', None, None, None,
            CRYPTPROTECT_UI_FORBIDDEN, ctypes.byref(blob_out)
        ):
            return plaintext
        try:
            encrypted = ctypes.string_at(blob_out.pbData, blob_out.cbData)
            return _DPAPI_PREFIX + base64.b64encode(encrypted).decode('ascii')
        finally:
            if blob_out.pbData:
                kernel32.LocalFree(blob_out.pbData)
    except Exception:
        return plaintext


def _dpapi_unprotect(stored: str) -> str:
    """Decrypt a DPAPI-protected secret string; passes through legacy plaintext unchanged."""
    if not stored or not isinstance(stored, str):
        return ''
    if not stored.startswith(_DPAPI_PREFIX):
        return stored
    if sys.platform != 'win32':
        return ''
    try:
        import ctypes
        from ctypes import wintypes

        class _DATA_BLOB(ctypes.Structure):
            _fields_ = [
                ('cbData', wintypes.DWORD),
                ('pbData', ctypes.POINTER(ctypes.c_ubyte)),
            ]

        crypt32 = ctypes.WinDLL('crypt32', use_last_error=True)
        kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)

        crypt32.CryptUnprotectData.argtypes = [
            ctypes.POINTER(_DATA_BLOB), ctypes.c_void_p, ctypes.c_void_p,
            ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(_DATA_BLOB)
        ]
        crypt32.CryptUnprotectData.restype = wintypes.BOOL
        kernel32.LocalFree.argtypes = [ctypes.c_void_p]
        kernel32.LocalFree.restype = ctypes.c_void_p

        enc = base64.b64decode(stored[len(_DPAPI_PREFIX):].encode('ascii'))
        if not enc:
            return ''
        buf = (ctypes.c_ubyte * len(enc)).from_buffer_copy(enc)
        blob_in = _DATA_BLOB(len(enc), buf)
        blob_out = _DATA_BLOB()
        CRYPTPROTECT_UI_FORBIDDEN = 0x01
        if not crypt32.CryptUnprotectData(
            ctypes.byref(blob_in), None, None, None, None,
            CRYPTPROTECT_UI_FORBIDDEN, ctypes.byref(blob_out)
        ):
            return ''
        try:
            plain_bytes = ctypes.string_at(blob_out.pbData, blob_out.cbData)
            return plain_bytes.decode('utf-8')
        finally:
            if blob_out.pbData:
                kernel32.LocalFree(blob_out.pbData)
    except Exception:
        return ''


def _platform_cli_search_dirs() -> List[Path]:
    """Return existing standard platform directories where CLI tools may live."""
    dirs: List[Path] = []
    home = Path.home()
    if sys.platform == 'win32':
        local_app = Path(os.environ.get('LOCALAPPDATA') or (home / 'AppData' / 'Local'))
        roaming_app = Path(os.environ.get('APPDATA') or (home / 'AppData' / 'Roaming'))
        user_prof = Path(os.environ.get('USERPROFILE') or home)
        prog_files = Path(os.environ.get('ProgramFiles') or r'C:\Program Files')
        raw_dirs = [
            local_app / 'agy' / 'bin',
            roaming_app / 'npm',
            user_prof / '.local' / 'bin',
            user_prof / 'scoop' / 'shims',
            prog_files / 'nodejs',
            local_app / 'Programs' / 'Ollama',
        ]
    elif sys.platform == 'darwin':
        raw_dirs = [
            Path('/opt/homebrew/bin'),
            Path('/usr/local/bin'),
            home / '.local' / 'bin',
            home / '.npm-global' / 'bin',
        ]
        nvm_dir = home / '.nvm' / 'versions' / 'node'
        if nvm_dir.is_dir():
            raw_dirs.extend(sorted(nvm_dir.glob('*/bin'), reverse=True))
    else:
        raw_dirs = [
            home / '.local' / 'bin',
            Path('/usr/local/bin'),
            Path('/usr/bin'),
            home / '.npm-global' / 'bin',
            Path('/snap/bin'),
        ]
        nvm_dir = home / '.nvm' / 'versions' / 'node'
        if nvm_dir.is_dir():
            raw_dirs.extend(sorted(nvm_dir.glob('*/bin'), reverse=True))

    seen = set()
    for d in raw_dirs:
        try:
            key = str(d)
            if key not in seen and d.is_dir():
                seen.add(key)
                dirs.append(d)
        except OSError:
            continue
    return dirs


def find_cli_executable(
    names: List[str],
    env_vars: Tuple[str, ...] = (),
    extra_paths: Optional[List[str]] = None,
    *,
    exclude_basenames: Tuple[str, ...] = (),
) -> str:
    """Locate a CLI executable across explicit paths, env vars, PATH, and standard platform dirs."""
    excluded = {e.strip().lower() for e in exclude_basenames if e and e.strip()}

    def _is_excluded(resolved_path: str) -> bool:
        if not excluded:
            return False
        return Path(resolved_path).name.lower() in excluded

    def _resolve_explicit(candidate: str) -> str:
        if not candidate or not isinstance(candidate, str):
            return ""
        cleaned = candidate.strip().strip('"').strip("'").strip()
        if not cleaned:
            return ""
        expanded = os.path.expandvars(os.path.expanduser(cleaned))
        p = Path(expanded)
        if p.is_file():
            resolved = os.path.abspath(str(p))
            if not _is_excluded(resolved):
                return resolved
            return ""
        which_hit = shutil.which(expanded)
        if which_hit and not _is_excluded(which_hit):
            return which_hit
        return ""

    for ep in (extra_paths or ()):
        hit = _resolve_explicit(ep)
        if hit:
            return hit

    for ev in (env_vars or ()):
        val = os.getenv(ev, '')
        if val:
            hit = _resolve_explicit(val)
            if hit:
                return hit

    clean_names = [n.strip() for n in (names or []) if n and isinstance(n, str) and n.strip()]
    for name in clean_names:
        which_hit = shutil.which(name)
        if which_hit and not _is_excluded(which_hit):
            return which_hit
        p = Path(os.path.expandvars(os.path.expanduser(name)))
        if p.is_file():
            resolved = os.path.abspath(str(p))
            if not _is_excluded(resolved):
                return resolved

    for d in _platform_cli_search_dirs():
        for name in clean_names:
            if sys.platform == 'win32' and not Path(name).suffix:
                win_variants = (f"{name}.cmd", f"{name}.exe", f"{name}.bat", name)
            else:
                win_variants = (name,)
            for variant in win_variants:
                cand = d / variant
                try:
                    if cand.is_file():
                        resolved = str(cand)
                        if not _is_excluded(resolved):
                            return resolved
                except OSError:
                    continue

    return ""


def _normalize_ollama_url(raw: str = "") -> str:
    """Normalize an Ollama base URL from explicit config or OLLAMA_HOST env var."""
    val = (raw or "").strip() or os.getenv("OLLAMA_HOST", "").strip() or "http://localhost:11434"
    if "://" not in val:
        val = f"http://{val}"
    return val.rstrip("/")


def probe_ollama_server(base_url: str = "", timeout: float = 2.0) -> Tuple[bool, List[str], str]:
    """Probe an Ollama server's /api/tags endpoint without external HTTP dependencies."""
    url = _normalize_ollama_url(base_url)
    endpoint = f"{url}/api/tags"
    try:
        req = urllib.request.Request(endpoint, method="GET")
        with urllib.request.urlopen(req, timeout=float(timeout or 2.0)) as resp:
            raw_body = resp.read().decode("utf-8", errors="replace")
        data = json.loads(raw_body) if raw_body.strip() else {}
        models: List[str] = []
        seen = set()
        for item in (data.get("models") or []):
            if isinstance(item, dict):
                name = str(item.get("name") or item.get("model") or "").strip()
            elif isinstance(item, str):
                name = item.strip()
            else:
                name = ""
            if name and name not in seen:
                seen.add(name)
                models.append(name)
        if models:
            return True, models, f"Connected to {url} ({len(models)} model(s))."
        return True, [], f"Connected to {url} (no models installed)."
    except urllib.error.URLError as exc:
        return False, [], f"Could not connect to {url}: {exc.reason}"
    except Exception as exc:
        return False, [], f"Could not connect to {url}: {exc}"


def _tokenize_and_validate_cli_command(command: str) -> List[str]:
    """Safely tokenize a CLI command string, rejecting shell metacharacters and resolving the executable."""
    if not command or not isinstance(command, str):
        raise ValueError("Empty CLI command.")
    raw = command.strip()
    if not raw:
        raise ValueError("Empty CLI command.")
    if _SHELL_META_RE.search(raw):
        raise ValueError("Unsafe shell metacharacters detected in CLI command.")
    tokens = shlex.split(raw, posix=(sys.platform != 'win32'))
    if sys.platform == 'win32':
        tokens = [
            t[1:-1] if len(t) >= 2 and t.startswith('"') and t.endswith('"') else t
            for t in tokens
        ]
    tokens = [t for t in tokens if t]
    if not tokens:
        raise ValueError("Empty CLI command.")
    exe = tokens[0]
    resolved = find_cli_executable([exe])
    if resolved:
        tokens[0] = resolved
    elif os.path.isfile(exe):
        tokens[0] = os.path.abspath(exe)
    else:
        raise FileNotFoundError(f'Executable "{exe}" was not found.')
    return tokens


def _build_safe_popen_args(tokens: List[str]) -> List[str]:
    """Build safe argument list for subprocess.run/Popen with shell=False (handles .cmd/.bat on Windows)."""
    if sys.platform == 'win32' and tokens and tokens[0].lower().endswith(('.cmd', '.bat')):
        cmd_exe = shutil.which("cmd.exe") or os.path.join(
            os.environ.get("SystemRoot", r"C:\Windows"), "System32", "cmd.exe"
        )
        return [cmd_exe, "/d", "/c"] + tokens
    return list(tokens)

# Define cross-platform font preferences
SANS_SERIF_FONTS = ["Segoe UI", "SF Pro Display", "Ubuntu", "DejaVu Sans", "Arial", "Helvetica"]
MONOSPACE_FONTS = ["Consolas", "SF Mono", "Monaco", "Ubuntu Mono", "DejaVu Sans Mono", "Courier New"]

# Font selection deferred until Tkinter root window exists
# Will use fallbacks if fonts can't be detected yet
SANS_FONT = select_best_font(SANS_SERIF_FONTS, "TkDefaultFont")
MONO_FONT = select_best_font(MONOSPACE_FONTS, "TkFixedFont")


class ToolTip:
    """Rich, screen-edge-clamped tooltip widget with multi-line wrap and dynamic text updates."""
    
    def __init__(self, widget, text, delay=400):
        self.widget = widget
        self.text = text
        self.delay = delay
        self.tooltip_window = None
        self.scheduled_id = None
        self.label = None
        
        widget.bind('<Enter>', self._on_enter, add=True)
        widget.bind('<Leave>', self._on_leave, add=True)
        widget.bind('<Button>', self._on_leave, add=True)
    
    def set_text(self, text):
        """Dynamically update tooltip text while widget is alive."""
        self.text = text
        if self.label and self.tooltip_window and self.tooltip_window.winfo_exists():
            self.label.config(text=text)
    
    def _on_enter(self, event=None):
        self._cancel_scheduled()
        self.scheduled_id = self.widget.after(self.delay, self._show_tooltip)
    
    def _on_leave(self, event=None):
        self._cancel_scheduled()
        self._hide_tooltip()
    
    def _cancel_scheduled(self):
        if self.scheduled_id:
            try:
                self.widget.after_cancel(self.scheduled_id)
            except Exception:
                pass
            self.scheduled_id = None
    
    def _show_tooltip(self):
        if self.tooltip_window or not self.widget.winfo_exists():
            return
        
        try:
            wx = self.widget.winfo_rootx()
            wy = self.widget.winfo_rooty()
            ww = self.widget.winfo_width()
            wh = self.widget.winfo_height()
        except Exception:
            return

        self.tooltip_window = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        
        self.label = tk.Label(
            tw, text=self.text, justify=tk.LEFT,
            background="#2e1065", foreground="#faf5ff",
            relief=tk.SOLID, borderwidth=1,
            font=(SANS_FONT, 9), padx=8, pady=5,
            wraplength=340
        )
        self.label.pack()
        tw.update_idletasks()
        
        tip_w = tw.winfo_reqwidth()
        tip_h = tw.winfo_reqheight()
        
        x = wx + (ww - tip_w) // 2
        y = wy + wh + 6
        
        screen_w = tw.winfo_screenwidth()
        screen_h = tw.winfo_screenheight()
        
        if x + tip_w > screen_w - 12:
            x = screen_w - tip_w - 12
        if x < 12:
            x = 12
        
        if y + tip_h > screen_h - 12:
            y = wy - tip_h - 6
            if y < 12:
                y = 12
        
        tw.wm_geometry(f"+{x}+{y}")
    
    def _hide_tooltip(self):
        if self.tooltip_window:
            try:
                self.tooltip_window.destroy()
            except Exception:
                pass
            self.tooltip_window = None
            self.label = None

# =============================================================================
# Data Classes
# =============================================================================

@dataclass
class ChatMessage:
    """Represents a single chat message"""
    role: str  # "user", "assistant", "system"
    content: str
    images: List[str] = field(default_factory=list)  # Base64-encoded images
    timestamp: str = field(default_factory=lambda: datetime.now().isoformat())
    
    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)
    
    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> 'ChatMessage':
        return cls(
            role=data.get('role', 'user'),
            content=data.get('content', ''),
            images=data.get('images', []),
            timestamp=data.get('timestamp', datetime.now().isoformat())
        )


# =============================================================================
# AI Settings Management
# =============================================================================

class AISettings:
    """Manages AI configuration settings with persistence"""
    
    CONFIG_FILE = Path.home() / '.markitdown_ai_config.json'
    
    # Default Anthropic models
    ANTHROPIC_MODELS = [
        "claude-sonnet-4-20250514",
        "claude-3-5-haiku-20241022",
        "claude-3-5-sonnet-20241022",
        "claude-3-opus-20240229",
    ]
    
    # Default Gemini models
    GEMINI_MODELS = [
        "gemini-2.5-flash",
        "gemini-2.5-pro",
        "gemini-2.0-flash",
        "gemini-1.5-pro",
        "gemini-1.5-flash",
    ]
    
    # Default Ollama models (populated dynamically)
    OLLAMA_MODELS = [
        "llama3.2",
        "llama3.1",
        "mistral",
        "codellama",
        "phi3",
    ]
    
    OPENAI_MODELS = ["gpt-6.3-astra", "gpt-4.1-mini"]
    CODEX_MODELS = ["CLI default"]

    # Default DeepSeek models
    DEEPSEEK_MODELS = [
        "deepseek-chat",
        "deepseek-reasoner",
    ]
    
    # Deprecated AGY model slugs from older versions (used to sanitize stale caches)
    DEPRECATED_AGY_MODELS = {
        "gemini-3.6-flash",
        "gemini-3.5-flash",
        "gemini-3.1-pro",
        "claude-sonnet-4.6",
        "claude-opus-4.6",
        "gpt-oss-120b",
        "gemini-2.5-flash",
    }

    # Default AGY models & efforts
    AGY_MODELS = [
        "gemini-3.8-flash-low",
        "gemini-3.8-flash-medium",
        "gemini-3.8-flash-high",
        "gemini-4-argon-low",
        "gemini-4-argon-medium",
        "gemini-4-argon-high",
        "claude-sonnet-5-5-low",
        "claude-sonnet-5-5-medium",
        "claude-sonnet-5-5-high",
        "claude-opus-5-5-low",
        "claude-opus-5-5-medium",
        "claude-opus-5-5-high",
        "gpt-oss-120b-medium",
    ]
    AGY_EFFORTS = ["low", "medium", "high", "xhigh", "max"]

    DEFAULT_HARNESSES = [
        {
            'name': 'Default Assistant',
            'prompt': 'You are a helpful AI assistant. You help users with their markdown documents, answer questions, and provide writing assistance.',
        },
        {
            'name': 'Academic & Formal Editor',
            'prompt': 'You are a formal, objective academic editor. Use a professional, scholarly, and emotionally neutral tone. Focus on conveying information clearly, concisely, and rigorously.',
        },
        {
            'name': 'Spreadsheet & Data Analyst',
            'prompt': 'You are a quantitative spreadsheet and data analyst. Provide accurate Excel-compatible formulas (SUM, AVERAGEIF, VLOOKUP, INDEX, MATCH, SPARKLINE), verify row/column structure, and format tabular outputs cleanly.',
        },
        {
            'name': 'Technical Documentation Writer',
            'prompt': 'You are a senior technical writer. Produce structured, unambiguous Markdown documentation with clear headings, tables, and reproducible examples.',
        },
        {
            'name': 'Code & LaTeX Specialist',
            'prompt': 'You are a software engineering and LaTeX typesetting specialist. Provide clean, well-structured code and valid LaTeX/KaTeX mathematical notation with minimal conversational filler.',
        },
    ]
    
    DEFAULT_SETTINGS = {
        'provider': 'agy',
        'api_key': '',
        'gemini_api_key': '',  # Separate API key for Gemini
        'openai_api_key': '',
        'deepseek_api_key': '',  # Separate API key for DeepSeek
        'ollama_url': 'http://localhost:11434',  # Ollama server URL
        'agy_path': '',  # Custom path to agy CLI executable
        'agy_model': 'gemini-3.8-flash-low',
        'agy_effort': 'low',
        'model': 'gemini-3.8-flash-low',
        'system_prompt': 'You are a helpful AI assistant. You help users with their markdown documents, answer questions, and provide writing assistance.',
        'active_harness': 'Default Assistant',
        'prompt_harnesses': [h.copy() for h in DEFAULT_HARNESSES],
        'max_tokens': 1000000,
        'temperature': 0.7,
        'top_p': 1.0,  # Nucleus sampling: consider tokens with top_p cumulative probability
        'top_k': 0,    # Consider only top_k tokens (0 = disabled/use default)
        'image_max_size': [512, 512],
        # Cached model lists (populated when Test/Refresh is successful)
        'cached_anthropic_models': [],
        'cached_gemini_models': [],
        'cached_ollama_models': [],
        'cached_deepseek_models': [],
        'cached_agy_models': [],
        # CLI provider & Codex CLI
        'codex_cli_path': '',
        'cli_command': '',  # e.g. 'claude -p {prompt_stdin}' or 'gh copilot chat'
        'cli_mode': 'auto',
        'cli_timeout': 120,
        # Context menu AI actions (right-click on selected text)
        'context_menu_actions': [
            {'name': 'Transfer to Chat', 'prompt': '', 'enabled': True},
            {'name': 'Rewrite', 'prompt': 'Rewrite the following, improving clarity and flow while preserving meaning. Return ONLY the rewritten text with no commentary:\n\n{selection}', 'enabled': True},
            {'name': 'Proofread', 'prompt': 'Proofread the following text. Return ONLY the corrected text with no commentary:\n\n{selection}', 'enabled': True},
            {'name': 'Spellcheck', 'prompt': 'Fix any spelling errors in the following text. Return ONLY the corrected text with no other output:\n\n{selection}', 'enabled': True},
            {'name': 'Summarize', 'prompt': 'Summarize the following text concisely:\n\n{selection}', 'enabled': True},
            {'name': 'Expand', 'prompt': 'Expand the following text with more detail while maintaining the same tone. Return ONLY the expanded text:\n\n{selection}', 'enabled': True},
        ],
    }
    
    def __init__(self):
        self.settings = self.DEFAULT_SETTINGS.copy()
        self.settings['prompt_harnesses'] = [h.copy() for h in self.DEFAULT_HARNESSES]
        self.load()
    
    def load(self) -> bool:
        """Load settings from config file"""
        try:
            if self.CONFIG_FILE.exists():
                with open(self.CONFIG_FILE, 'r', encoding='utf-8') as f:
                    saved = json.load(f)
                    self.settings.update(saved)
                # Decrypt any DPAPI-protected API keys into in-memory settings
                for secret_key in _SECRET_KEYS:
                    val = self.settings.get(secret_key, '')
                    if val:
                        self.settings[secret_key] = _dpapi_unprotect(str(val))
                # Ensure prompt harnesses are valid and non-empty
                harnesses = self.settings.get('prompt_harnesses')
                if not isinstance(harnesses, list) or not harnesses:
                    self.settings['prompt_harnesses'] = [h.copy() for h in self.DEFAULT_HARNESSES]
                else:
                    clean_h = [
                        {'name': str(h['name']).strip(), 'prompt': str(h.get('prompt', ''))}
                        for h in harnesses if isinstance(h, dict) and str(h.get('name', '')).strip()
                    ]
                    self.settings['prompt_harnesses'] = clean_h if clean_h else [h.copy() for h in self.DEFAULT_HARNESSES]
                if not self.settings.get('active_harness'):
                    self.settings['active_harness'] = self.settings['prompt_harnesses'][0]['name']
                # Sanitize stale cached AGY models from older fallback lists
                cached_agy = self.settings.get('cached_agy_models', [])
                if cached_agy:
                    self.settings['cached_agy_models'] = [
                        m for m in cached_agy if m not in self.DEPRECATED_AGY_MODELS
                    ]
                if self.settings.get('agy_model') in self.DEPRECATED_AGY_MODELS:
                    self.settings['agy_model'] = self.AGY_MODELS[0]
                if (self.settings.get('provider') in ('agy', 'antigravity')
                        and self.settings.get('model') in self.DEPRECATED_AGY_MODELS):
                    self.settings['model'] = self.settings['agy_model']
                return True
        except Exception as e:
            print(f"Error loading AI settings: {e}")
        return False
    
    def save(self) -> bool:
        """Save settings to config file with DPAPI-encrypted API secrets and restricted permissions."""
        config_path = Path(self.CONFIG_FILE)
        tmp_file = config_path.parent / f"{config_path.name}.{uuid.uuid4().hex[:6]}.tmp"
        try:
            to_save = dict(self.settings)
            for secret_key in _SECRET_KEYS:
                val = to_save.get(secret_key, '')
                if val:
                    to_save[secret_key] = _dpapi_protect(str(val))
            config_path.parent.mkdir(parents=True, exist_ok=True)
            with open(tmp_file, 'w', encoding='utf-8') as f:
                json.dump(to_save, f, indent=2)
            os.replace(tmp_file, config_path)
            _restrict_file_permissions(config_path, is_dir=False)
            return True
        except Exception as e:
            print(f"Error saving AI settings: {e}")
            try:
                if tmp_file.exists():
                    tmp_file.unlink()
            except Exception:
                pass
            return False
    
    def get(self, key: str, default=None):
        """Get a setting value"""
        return self.settings.get(key, default)
    
    def set(self, key: str, value):
        """Set a setting value"""
        self.settings[key] = value
    
    @property
    def provider(self) -> str:
        return self.settings.get('provider', 'anthropic')
    
    @provider.setter
    def provider(self, value: str):
        self.settings['provider'] = value
    
    @property
    def api_key(self) -> str:
        return self.settings.get('api_key', '')
    
    @api_key.setter
    def api_key(self, value: str):
        self.settings['api_key'] = value
    
    @property
    def model(self) -> str:
        return self.settings.get('model', 'claude-3-5-haiku-20241022')
    
    @model.setter
    def model(self, value: str):
        self.settings['model'] = value
    
    @property
    def system_prompt(self) -> str:
        return self.settings.get('system_prompt', '')
    
    @system_prompt.setter
    def system_prompt(self, value: str):
        self.settings['system_prompt'] = value
    
    @property
    def max_tokens(self) -> int:
        val = self.settings.get('max_tokens', 1000000)
        try:
            return max(256, min(2000000, int(val)))
        except (ValueError, TypeError):
            return 1000000
    
    @max_tokens.setter
    def max_tokens(self, value: int):
        self.settings['max_tokens'] = value
    
    @property
    def temperature(self) -> float:
        return self.settings.get('temperature', 0.7)
    
    @temperature.setter
    def temperature(self, value: float):
        self.settings['temperature'] = value
    
    @property
    def chat_font_size(self) -> int:
        try:
            return max(8, min(24, int(self.settings.get('chat_font_size', 10))))
        except (TypeError, ValueError):
            return 10
    
    @chat_font_size.setter
    def chat_font_size(self, value: int):
        self.settings['chat_font_size'] = max(8, min(24, int(value)))
    
    @property
    def history_limit(self) -> int:
        """Number of trailing chat messages sent as context (0 = all)."""
        try:
            return max(0, int(self.settings.get('history_limit', 10)))
        except (TypeError, ValueError):
            return 10
    
    @history_limit.setter
    def history_limit(self, value: int):
        self.settings['history_limit'] = max(0, int(value))
    
    @property
    def image_max_size(self) -> tuple:
        size = self.settings.get('image_max_size', [512, 512])
        return tuple(size)
    
    @image_max_size.setter
    def image_max_size(self, value: tuple):
        self.settings['image_max_size'] = list(value)
    
    @property
    def top_p(self) -> float:
        return self.settings.get('top_p', 1.0)
    
    @top_p.setter
    def top_p(self, value: float):
        self.settings['top_p'] = value
    
    @property
    def top_k(self) -> int:
        return self.settings.get('top_k', 0)
    
    @top_k.setter
    def top_k(self, value: int):
        self.settings['top_k'] = value
    
    @property
    def gemini_api_key(self) -> str:
        return self.settings.get('gemini_api_key', '')
    
    @gemini_api_key.setter
    def gemini_api_key(self, value: str):
        self.settings['gemini_api_key'] = value
    
    @property
    def deepseek_api_key(self) -> str:
        return self.settings.get('deepseek_api_key', '')
    
    @deepseek_api_key.setter
    def deepseek_api_key(self, value: str):
        self.settings['deepseek_api_key'] = value
    
    @property
    def ollama_url(self) -> str:
        raw = (self.settings.get('ollama_url', '') or '').strip()
        env_host = os.getenv('OLLAMA_HOST', '').strip()
        if (not raw or raw == 'http://localhost:11434') and env_host:
            return _normalize_ollama_url(env_host)
        return _normalize_ollama_url(raw)
    
    @ollama_url.setter
    def ollama_url(self, value: str):
        self.settings['ollama_url'] = value

    @property
    def codex_cli_path(self) -> str:
        return str(self.settings.get('codex_cli_path', '') or '').strip()

    @codex_cli_path.setter
    def codex_cli_path(self, value: str):
        self.settings['codex_cli_path'] = str(value or '').strip()

    @property
    def cli_command(self) -> str:
        return self.settings.get('cli_command', '')

    @cli_command.setter
    def cli_command(self, value: str):
        self.settings['cli_command'] = value

    @property
    def cli_mode(self) -> str:
        val = str(self.settings.get('cli_mode', 'auto') or 'auto').strip().lower()
        return val if val in ('auto', 'oneshot', 'interactive') else 'auto'

    @cli_mode.setter
    def cli_mode(self, value: str):
        val = str(value or 'auto').strip().lower()
        self.settings['cli_mode'] = val if val in ('auto', 'oneshot', 'interactive') else 'auto'

    @property
    def cli_timeout(self) -> int:
        try:
            return max(5, int(self.settings.get('cli_timeout', 120)))
        except (TypeError, ValueError):
            return 120

    @cli_timeout.setter
    def cli_timeout(self, value: int):
        try:
            self.settings['cli_timeout'] = max(5, int(value))
        except (TypeError, ValueError):
            self.settings['cli_timeout'] = 120

    @property
    def agy_path(self) -> str:
        return self.settings.get('agy_path', '')

    @agy_path.setter
    def agy_path(self, value: str):
        self.settings['agy_path'] = value

    @property
    def agy_model(self) -> str:
        return self.settings.get('agy_model', self.AGY_MODELS[0])

    @agy_model.setter
    def agy_model(self, value: str):
        self.settings['agy_model'] = value

    @property
    def agy_effort(self) -> str:
        return self.settings.get('agy_effort', 'low')

    @agy_effort.setter
    def agy_effort(self, value: str):
        self.settings['agy_effort'] = value

    def is_configured(self) -> bool:
        """Check if API key or CLI backend is configured for current provider"""
        if self.provider == 'openai':
            return bool(self.get('openai_api_key') or os.getenv('OPENAI_API_KEY'))
        if self.provider == 'codex':
            return bool(find_codex_cli_command(self.codex_cli_path))
        if self.provider in ('agy', 'antigravity'):
            cmd = self.agy_path or find_antigravity_cli_command()
            return bool(cmd)
        elif self.provider == 'gemini':
            return bool(self.gemini_api_key or os.getenv('GEMINI_API_KEY') or os.getenv('GOOGLE_API_KEY'))
        elif self.provider == 'deepseek':
            return bool(self.deepseek_api_key or os.getenv('DEEPSEEK_API_KEY'))
        elif self.provider == 'ollama':
            return bool(self.ollama_url)
        elif self.provider == 'cli':
            return bool(self.cli_command)
        return bool(self.api_key or os.getenv('ANTHROPIC_API_KEY'))
    
    def get_available_models(self) -> List[str]:
        """Get available models for current provider"""
        if self.provider == "openai":
            return self.get("cached_openai_models") or self.OPENAI_MODELS.copy()
        if self.provider == "codex":
            return self.CODEX_MODELS.copy()
        if self.provider in ('agy', 'antigravity'):
            cached = self.settings.get('cached_agy_models', [])
            return cached if cached else self.AGY_MODELS.copy()
        elif self.provider == 'anthropic':
            return self.ANTHROPIC_MODELS.copy()
        elif self.provider == 'gemini':
            return self.GEMINI_MODELS.copy()
        elif self.provider == 'deepseek':
            return self.DEEPSEEK_MODELS.copy()
        elif self.provider == 'ollama':
            return self.OLLAMA_MODELS.copy()
        return []
    
    def get_current_api_key(self) -> str:
        """Get API key for current provider"""
        if self.provider == "openai":
            return self.get("openai_api_key") or os.getenv("OPENAI_API_KEY", "")
        if self.provider == "codex":
            return ""
        if self.provider == 'gemini':
            return self.gemini_api_key or os.getenv("GEMINI_API_KEY", "") or os.getenv("GOOGLE_API_KEY", "")
        elif self.provider == 'deepseek':
            return self.deepseek_api_key or os.getenv("DEEPSEEK_API_KEY", "")
        elif self.provider == 'ollama':
            return ''  # Ollama doesn't use API keys
        return self.api_key or os.getenv("ANTHROPIC_API_KEY", "")

    @property
    def context_menu_actions(self) -> list:
        """Get context menu AI actions"""
        return self.settings.get('context_menu_actions', self.DEFAULT_SETTINGS['context_menu_actions'])

    @context_menu_actions.setter
    def context_menu_actions(self, value: list):
        self.settings['context_menu_actions'] = value

    def get_enabled_context_actions(self) -> list:
        """Get only enabled context menu actions"""
        return [a for a in self.context_menu_actions if a.get('enabled', True)]

    # ------------------------------------------------------------------
    # Reusable System Instruction Harnesses
    # ------------------------------------------------------------------

    @property
    def prompt_harnesses(self) -> List[Dict[str, str]]:
        """Get list of saved instruction harnesses ({'name': ..., 'prompt': ...})."""
        harnesses = self.settings.get('prompt_harnesses')
        if not isinstance(harnesses, list) or not harnesses:
            harnesses = [h.copy() for h in self.DEFAULT_HARNESSES]
            self.settings['prompt_harnesses'] = harnesses
        return harnesses

    @prompt_harnesses.setter
    def prompt_harnesses(self, value: List[Dict[str, str]]):
        clean = [
            {'name': str(h['name']).strip(), 'prompt': str(h.get('prompt', ''))}
            for h in (value or []) if isinstance(h, dict) and str(h.get('name', '')).strip()
        ]
        self.settings['prompt_harnesses'] = clean if clean else [h.copy() for h in self.DEFAULT_HARNESSES]

    @property
    def active_harness(self) -> str:
        name = self.settings.get('active_harness', '')
        names = self.get_harness_names()
        if name in names:
            return name
        return names[0] if names else 'Default Assistant'

    @active_harness.setter
    def active_harness(self, value: str):
        self.settings['active_harness'] = str(value).strip()

    def get_harness_names(self) -> List[str]:
        return [h['name'] for h in self.prompt_harnesses]

    def get_harness_prompt(self, name: str) -> Optional[str]:
        for h in self.prompt_harnesses:
            if h['name'] == name:
                return h.get('prompt', '')
        return None

    def save_harness(self, name: str, prompt: str) -> bool:
        """Insert or update a named instruction harness, set it active, and persist."""
        clean_name = str(name or '').strip()
        if not clean_name:
            return False
        harnesses = [dict(h) for h in self.prompt_harnesses]
        updated = False
        for h in harnesses:
            if h['name'] == clean_name:
                h['prompt'] = prompt
                updated = True
                break
        if not updated:
            harnesses.append({'name': clean_name, 'prompt': prompt})
        self.settings['prompt_harnesses'] = harnesses
        self.settings['active_harness'] = clean_name
        self.settings['system_prompt'] = prompt
        return self.save()

    def rename_harness(self, old_name: str, new_name: str) -> bool:
        """Rename an existing harness if new_name is non-empty and unused."""
        old_clean = str(old_name or '').strip()
        new_clean = str(new_name or '').strip()
        if not old_clean or not new_clean or old_clean == new_clean:
            return False
        harnesses = [dict(h) for h in self.prompt_harnesses]
        if any(h['name'] == new_clean for h in harnesses):
            return False
        found = False
        for h in harnesses:
            if h['name'] == old_clean:
                h['name'] = new_clean
                found = True
                break
        if not found:
            return False
        self.settings['prompt_harnesses'] = harnesses
        if self.settings.get('active_harness') == old_clean:
            self.settings['active_harness'] = new_clean
        return self.save()

    def delete_harness(self, name: str) -> bool:
        """Delete a named harness while ensuring at least one harness always remains."""
        clean_name = str(name or '').strip()
        harnesses = [dict(h) for h in self.prompt_harnesses if h['name'] != clean_name]
        if not harnesses:
            harnesses = [self.DEFAULT_HARNESSES[0].copy()]
        self.settings['prompt_harnesses'] = harnesses
        if self.settings.get('active_harness') == clean_name or self.active_harness not in [h['name'] for h in harnesses]:
            self.settings['active_harness'] = harnesses[0]['name']
            self.settings['system_prompt'] = harnesses[0]['prompt']
        return self.save()

    def select_harness(self, name: str) -> Optional[str]:
        """Activate a named harness, sync system_prompt to its instructions, and persist."""
        prompt = self.get_harness_prompt(name)
        if prompt is None:
            return None
        self.settings['active_harness'] = name
        self.settings['system_prompt'] = prompt
        self.save()
        return prompt


# =============================================================================
# Chat History Management
# =============================================================================

class ChatHistoryManager:
    """Manages per-document chat history with branching and atomic persistence."""

    HISTORY_DIR = Path.home() / '.markitdown_chat_history'

    def __init__(self):
        # Ensure history directory exists with restricted permissions
        self.HISTORY_DIR.mkdir(parents=True, exist_ok=True)
        _restrict_file_permissions(self.HISTORY_DIR, is_dir=True)

    @staticmethod
    def _normalize_document_key(document_path: str) -> str:
        """Normalize filesystem paths consistently while leaving virtual keys intact."""
        if document_path.startswith(('untitled:', 'sheet:')):
            return document_path
        return os.path.normcase(os.path.abspath(document_path))

    def _get_document_hash(self, document_path: Optional[str], content: str = "") -> str:
        """Generate unique hash for a document"""
        if document_path:
            norm_path = self._normalize_document_key(document_path)
            return hashlib.md5(norm_path.encode('utf-8')).hexdigest()[:16]
        elif content:
            return hashlib.md5(content.encode('utf-8')).hexdigest()[:16]
        return "unsaved_default"

    def _get_history_file(self, doc_hash: str) -> Path:
        """Get the history file path for a document"""
        return self.HISTORY_DIR / f"{doc_hash}.json"

    def migrate_document_history(self, old_path: str, new_path: str) -> bool:
        """Copy/move a document's chat history (e.g. untitled tab) to its new saved path hash."""
        if not old_path or not new_path:
            return False
        old_hash = self._get_document_hash(old_path)
        new_hash = self._get_document_hash(new_path)
        if old_hash == new_hash:
            return False
        old_file = self._get_history_file(old_hash)
        new_file = self._get_history_file(new_hash)
        if not old_file.exists():
            return False

        _, old_data = self._load_doc_data(old_path)
        old_has_msgs = any(b.get('messages') for b in old_data.get('branches', {}).values())
        now = datetime.now().isoformat()

        if new_file.exists():
            _, new_data = self._load_doc_data(new_path)
            new_has_msgs = any(b.get('messages') for b in new_data.get('branches', {}).values())
            if new_has_msgs:
                if not old_has_msgs:
                    try:
                        old_file.unlink()
                    except Exception:
                        pass
                    return False
                for bid, bdata in old_data.get('branches', {}).items():
                    if not bdata.get('messages'):
                        continue
                    target_bid = bid
                    while target_bid in new_data['branches']:
                        target_bid = f"b_{uuid.uuid4().hex[:8]}"
                    bcopy = dict(bdata)
                    bcopy['id'] = target_bid
                    new_data['branches'][target_bid] = bcopy
                    if bid == old_data.get('active_branch'):
                        new_data['active_branch'] = target_bid
                new_data['document_path'] = new_path
                new_data['last_updated'] = now
                self._write_doc_data(new_file, new_data)
                try:
                    old_file.unlink()
                except Exception:
                    pass
                return True

        old_data['document_path'] = new_path
        old_data['last_updated'] = now
        self._write_doc_data(new_file, old_data)
        try:
            old_file.unlink()
        except Exception:
            pass
        return True

    @staticmethod
    def _empty_doc_data(document_path: Optional[str]) -> Dict[str, Any]:
        now = datetime.now().isoformat()
        return {
            'schema_version': 2,
            'document_path': document_path,
            'last_updated': now,
            'active_branch': 'b_main',
            'branches': {
                'b_main': {
                    'id': 'b_main',
                    'name': 'Main',
                    'parent_branch_id': None,
                    'fork_index': None,
                    'created_at': now,
                    'last_updated': now,
                    'messages': [],
                }
            },
        }

    def _load_doc_data(self, document_path: Optional[str] = None, content: str = "") -> Tuple[Path, Dict[str, Any]]:
        """Load per-document history JSON, auto-migrating v1 format in memory to v2."""
        doc_hash = self._get_document_hash(document_path, content)
        history_file = self._get_history_file(doc_hash)
        if not history_file.exists():
            return history_file, self._empty_doc_data(document_path)
        try:
            with open(history_file, 'r', encoding='utf-8') as f:
                raw = json.load(f)
            if not isinstance(raw, dict):
                return history_file, self._empty_doc_data(document_path)
            if isinstance(raw.get('branches'), dict) and raw['branches']:
                branches: Dict[str, Dict[str, Any]] = {}
                now = datetime.now().isoformat()
                for bid, bdata in raw['branches'].items():
                    if not isinstance(bdata, dict):
                        continue
                    branches[bid] = {
                        'id': bdata.get('id', bid),
                        'name': bdata.get('name', 'Main' if bid == 'b_main' else bid),
                        'parent_branch_id': bdata.get('parent_branch_id'),
                        'fork_index': bdata.get('fork_index'),
                        'created_at': bdata.get('created_at', now),
                        'last_updated': bdata.get('last_updated', now),
                        'messages': list(bdata.get('messages', []) or []),
                    }
                if not branches:
                    return history_file, self._empty_doc_data(document_path)
                active = raw.get('active_branch')
                if active not in branches:
                    active = 'b_main' if 'b_main' in branches else next(iter(branches))
                data = {
                    'schema_version': 2,
                    'document_path': raw.get('document_path', document_path),
                    'last_updated': raw.get('last_updated', now),
                    'active_branch': active,
                    'branches': branches,
                }
                return history_file, data

            # Migrate v1 schema ('messages' list at top level) in memory
            now = raw.get('last_updated') or datetime.now().isoformat()
            migrated = {
                'schema_version': 2,
                'document_path': raw.get('document_path', document_path),
                'last_updated': now,
                'active_branch': 'b_main',
                'branches': {
                    'b_main': {
                        'id': 'b_main',
                        'name': 'Main',
                        'parent_branch_id': None,
                        'fork_index': None,
                        'created_at': now,
                        'last_updated': now,
                        'messages': list(raw.get('messages', []) or []),
                    }
                },
            }
            return history_file, migrated
        except Exception as e:
            print(f"Error loading chat history: {e}")
            return history_file, self._empty_doc_data(document_path)

    def _write_doc_data(self, history_file: Path, data: Dict[str, Any]) -> None:
        """Atomically persist document history using temp file + os.replace."""
        tmp_file = history_file.parent / f"{history_file.name}.{uuid.uuid4().hex[:6]}.tmp"
        try:
            history_file.parent.mkdir(parents=True, exist_ok=True)
            with open(tmp_file, 'w', encoding='utf-8') as f:
                json.dump(data, f, indent=2)
            os.replace(tmp_file, history_file)
            _restrict_file_permissions(history_file, is_dir=False)
        except Exception as e:
            print(f"Error saving chat history: {e}")
            try:
                if tmp_file.exists():
                    tmp_file.unlink()
            except Exception:
                pass

    @staticmethod
    def _ordered_branch_ids(branches: Dict[str, Dict[str, Any]]) -> List[str]:
        others = sorted(
            (bid for bid in branches if bid != 'b_main'),
            key=lambda bid: (branches[bid].get('created_at', ''), bid),
        )
        return (['b_main'] if 'b_main' in branches else []) + others

    def get_history(self, document_path: Optional[str] = None, content: str = "",
                    branch_id: Optional[str] = None) -> List[ChatMessage]:
        """Get chat history for a document (active branch by default)."""
        _, data = self._load_doc_data(document_path, content)
        bid = branch_id or data['active_branch']
        branch = data['branches'].get(bid)
        if not branch:
            return []
        return [ChatMessage.from_dict(m) for m in branch.get('messages', [])]

    def save_history(self, messages: List[ChatMessage], document_path: Optional[str] = None,
                     content: str = "", branch_id: Optional[str] = None):
        """Save chat history for a document branch while preserving sibling branches."""
        history_file, data = self._load_doc_data(document_path, content)
        bid = branch_id or data['active_branch']
        now = datetime.now().isoformat()
        if bid not in data['branches']:
            data['branches'][bid] = {
                'id': bid,
                'name': 'Main' if bid == 'b_main' else bid,
                'parent_branch_id': None,
                'fork_index': None,
                'created_at': now,
                'last_updated': now,
                'messages': [],
            }
        data['branches'][bid]['messages'] = [m.to_dict() for m in messages]
        data['branches'][bid]['last_updated'] = now
        data['last_updated'] = now
        if document_path is not None:
            data['document_path'] = document_path
        self._write_doc_data(history_file, data)

    def add_message(self, message: ChatMessage, document_path: Optional[str] = None,
                    content: str = "", branch_id: Optional[str] = None):
        """Add a message to a document branch's history."""
        history_file, data = self._load_doc_data(document_path, content)
        bid = branch_id or data['active_branch']
        now = datetime.now().isoformat()
        if bid not in data['branches']:
            data['branches'][bid] = {
                'id': bid,
                'name': 'Main' if bid == 'b_main' else bid,
                'parent_branch_id': None,
                'fork_index': None,
                'created_at': now,
                'last_updated': now,
                'messages': [],
            }
        data['branches'][bid]['messages'].append(message.to_dict())
        data['branches'][bid]['last_updated'] = now
        data['last_updated'] = now
        if document_path is not None:
            data['document_path'] = document_path
        self._write_doc_data(history_file, data)

    def clear_history(self, document_path: Optional[str] = None, content: str = ""):
        """Clear history for a document"""
        doc_hash = self._get_document_hash(document_path, content)
        history_file = self._get_history_file(doc_hash)

        try:
            if history_file.exists():
                history_file.unlink()
        except Exception as e:
            print(f"Error clearing chat history: {e}")

    def clear_branch(
        self,
        branch_id: Optional[str] = None,
        document_path: Optional[str] = None,
        content: str = "",
    ) -> None:
        """Clear all messages in a single branch while preserving sibling branches."""
        history_file, data = self._load_doc_data(document_path, content)
        bid = branch_id or data['active_branch']
        now = datetime.now().isoformat()
        if bid not in data['branches']:
            data['branches'][bid] = {
                'id': bid,
                'name': 'Main' if bid == 'b_main' else bid,
                'parent_branch_id': None,
                'fork_index': None,
                'created_at': now,
                'last_updated': now,
                'messages': [],
            }
        else:
            data['branches'][bid]['messages'] = []
            data['branches'][bid]['last_updated'] = now
        data['last_updated'] = now
        if document_path is not None:
            data['document_path'] = document_path
        self._write_doc_data(history_file, data)

    def list_branches(self, document_path: Optional[str] = None,
                      content: str = "") -> Tuple[str, List[Dict[str, Any]]]:
        """Return (active_branch_id, ordered list of branch metadata dicts)."""
        _, data = self._load_doc_data(document_path, content)
        branches = data['branches']
        ordered = []
        for bid in self._ordered_branch_ids(branches):
            b = branches[bid]
            ordered.append({
                'id': b['id'],
                'name': b['name'],
                'parent_branch_id': b.get('parent_branch_id'),
                'fork_index': b.get('fork_index'),
                'created_at': b.get('created_at'),
                'last_updated': b.get('last_updated'),
                'message_count': len(b.get('messages', [])),
            })
        return data['active_branch'], ordered

    def get_active_branch_id(self, document_path: Optional[str] = None, content: str = "") -> str:
        """Return the active branch ID for a document."""
        _, data = self._load_doc_data(document_path, content)
        return data['active_branch']

    def switch_branch(self, branch_id: str, document_path: Optional[str] = None,
                      content: str = "") -> List[ChatMessage]:
        """Set active_branch to branch_id and return its messages."""
        history_file, data = self._load_doc_data(document_path, content)
        if branch_id in data['branches']:
            data['active_branch'] = branch_id
            data['last_updated'] = datetime.now().isoformat()
            if history_file.exists() or len(data['branches']) > 1 or branch_id != 'b_main':
                self._write_doc_data(history_file, data)
            target = data['branches'][branch_id]
        else:
            target = data['branches'][data['active_branch']]
        return [ChatMessage.from_dict(m) for m in target.get('messages', [])]

    def rename_branch(self, branch_id: str, new_name: str, document_path: Optional[str] = None,
                      content: str = "") -> bool:
        """Rename a branch and persist atomically."""
        clean = (new_name or "").strip()
        if not clean:
            return False
        history_file, data = self._load_doc_data(document_path, content)
        if branch_id not in data['branches']:
            return False
        now = datetime.now().isoformat()
        data['branches'][branch_id]['name'] = clean
        data['branches'][branch_id]['last_updated'] = now
        data['last_updated'] = now
        self._write_doc_data(history_file, data)
        return True

    def delete_branch(self, branch_id: str, document_path: Optional[str] = None,
                      content: str = "") -> Optional[str]:
        """Delete a branch unless it is the last remaining branch; return new active branch ID."""
        history_file, data = self._load_doc_data(document_path, content)
        if branch_id not in data['branches'] or len(data['branches']) <= 1:
            return None
        del data['branches'][branch_id]
        if data['active_branch'] == branch_id:
            data['active_branch'] = self._ordered_branch_ids(data['branches'])[0]
        data['last_updated'] = datetime.now().isoformat()
        self._write_doc_data(history_file, data)
        return data['active_branch']

    def create_fork(
        self,
        fork_index: int,
        branch_name: Optional[str] = None,
        source_branch_id: Optional[str] = None,
        source_messages: Optional[List[ChatMessage]] = None,
        document_path: Optional[str] = None,
        content: str = "",
    ) -> str:
        """Fork a new branch copying prefix [:fork_index], make it active, and persist atomically."""
        history_file, data = self._load_doc_data(document_path, content)
        branches = data['branches']
        src_id = source_branch_id if (source_branch_id and source_branch_id in branches) else data['active_branch']
        idx = max(0, int(fork_index))
        if source_messages is not None:
            if not branches[src_id]['messages'] and source_messages:
                branches[src_id]['messages'] = [m.to_dict() for m in source_messages]
            base_msgs = [m.to_dict() for m in source_messages[:idx]]
        else:
            base_msgs = list(branches[src_id].get('messages', [])[:idx])

        new_id = f"b_{uuid.uuid4().hex[:8]}"
        while new_id in branches:
            new_id = f"b_{uuid.uuid4().hex[:8]}"

        now = datetime.now().isoformat()
        clean_name = (branch_name or "").strip() or f"Branch {len(branches) + 1}"
        branches[new_id] = {
            'id': new_id,
            'name': clean_name,
            'parent_branch_id': src_id,
            'fork_index': idx,
            'created_at': now,
            'last_updated': now,
            'messages': base_msgs,
        }
        data['active_branch'] = new_id
        data['last_updated'] = now
        if document_path is not None:
            data['document_path'] = document_path
        self._write_doc_data(history_file, data)
        return new_id

    def get_turn_siblings(
        self,
        idx: int,
        active_messages: Optional[List[ChatMessage]] = None,
        branch_id: Optional[str] = None,
        document_path: Optional[str] = None,
        content: str = "",
    ) -> List[str]:
        """Return ordered branch IDs sharing exact prefix [:idx] when branches diverge at idx."""
        if idx is None or idx < 0:
            return []
        _, data = self._load_doc_data(document_path, content)
        branches = data['branches']
        if len(branches) <= 1:
            return []

        cur_bid = branch_id if (branch_id and branch_id in branches) else data['active_branch']
        if active_messages is not None:
            cur_pairs = [(m.role, m.content) for m in active_messages]
        else:
            cur_pairs = [
                (m.get('role', 'user'), m.get('content', ''))
                for m in branches[cur_bid].get('messages', [])
            ]
        if len(cur_pairs) <= idx:
            return []
        target_prefix = cur_pairs[:idx]

        matching: List[str] = []
        for bid in self._ordered_branch_ids(branches):
            if bid == cur_bid and active_messages is not None:
                b_pairs = cur_pairs
            else:
                b_pairs = [
                    (m.get('role', 'user'), m.get('content', ''))
                    for m in branches[bid].get('messages', [])
                ]
            if len(b_pairs) > idx and b_pairs[:idx] == target_prefix:
                matching.append(bid)

        if len(matching) <= 1:
            return []

        distinct_at_idx = set()
        has_fork_at_idx = False
        for bid in matching:
            b = branches[bid]
            if b.get('fork_index') == idx:
                has_fork_at_idx = True
            if bid == cur_bid and active_messages is not None:
                distinct_at_idx.add(cur_pairs[idx])
            else:
                m = b['messages'][idx]
                distinct_at_idx.add((m.get('role', 'user'), m.get('content', '')))

        if len(distinct_at_idx) > 1 or has_fork_at_idx:
            return matching
        return []


# =============================================================================
# Image Processing Utilities
# =============================================================================

class ImageProcessor:
    """Utility class for processing images for LLM APIs"""
    
    @staticmethod
    def _to_rgb(img: 'Image.Image') -> 'Image.Image':
        """Convert any PIL Image mode cleanly to RGB, compositing alpha over white."""
        if img.mode == 'RGB':
            return img
        if 'A' in img.mode or (img.mode == 'P' and 'transparency' in getattr(img, 'info', {})):
            rgba = img.convert('RGBA')
            bg = Image.new('RGB', rgba.size, (255, 255, 255))
            bg.paste(rgba, mask=rgba.split()[3])
            return bg
        return img.convert('RGB')

    @staticmethod
    def encode_image_to_base64(image_path: str, max_size: tuple = (512, 512)) -> Optional[str]:
        """Load an image, resize it, and encode to base64"""
        if not PIL_AVAILABLE:
            return None
        
        try:
            with Image.open(image_path) as img:
                # Convert any non-RGB mode cleanly to RGB before JPEG encoding
                img = ImageProcessor._to_rgb(img)
                
                # Resize maintaining aspect ratio
                img.thumbnail(max_size, Image.Resampling.LANCZOS)
                
                # Save to bytes
                from io import BytesIO
                buffer = BytesIO()
                img.save(buffer, format='JPEG', quality=85)
                return base64.b64encode(buffer.getvalue()).decode('utf-8')
        except Exception as e:
            print(f"Error encoding image: {e}")
            return None
    
    @staticmethod
    def resize_base64_image(base64_data: str, max_size: tuple = (512, 512)) -> Optional[str]:
        """Resize a base64-encoded image"""
        if not PIL_AVAILABLE:
            return base64_data
        
        try:
            from io import BytesIO
            
            # Decode base64
            image_data = base64.b64decode(base64_data)
            img = Image.open(BytesIO(image_data))
            
            # Check if resize is needed
            if img.size[0] <= max_size[0] and img.size[1] <= max_size[1]:
                return base64_data
            
            # Convert and resize
            img = ImageProcessor._to_rgb(img)
            img.thumbnail(max_size, Image.Resampling.LANCZOS)
            
            # Re-encode
            buffer = BytesIO()
            img.save(buffer, format='JPEG', quality=85)
            return base64.b64encode(buffer.getvalue()).decode('utf-8')
        except Exception as e:
            print(f"Error resizing image: {e}")
            return base64_data


# =============================================================================
# Abstract LLM Client
# =============================================================================

class LLMClient(ABC):
    """Abstract base class for LLM API clients"""
    
    @abstractmethod
    def send_message(
        self,
        messages: List[ChatMessage],
        system_prompt: str = "",
        max_tokens: int = 1000000,
        temperature: float = 0.7,
        on_chunk: Optional[Callable[[str], None]] = None
    ) -> str:
        """Send a message and get a response (optionally streaming)"""
        pass
    
    @abstractmethod
    def get_available_models(self) -> List[str]:
        """Get list of available models"""
        pass
    
    @abstractmethod
    def test_connection(self) -> tuple[bool, str]:
        """Test API connection. Returns (success, message)"""
        pass


# =============================================================================
# Anthropic Client Implementation
# =============================================================================

class AnthropicClient(LLMClient):
    """Anthropic Claude API client"""
    
    # Fallback models if API fetch fails
    DEFAULT_MODELS = [
        "claude-sonnet-4-20250514",
        "claude-3-5-haiku-20241022",
        "claude-3-5-sonnet-20241022",
        "claude-3-opus-20240229",
    ]
    
    def __init__(self, api_key: str = ""):
        api_key = (api_key or "").strip() or os.getenv('ANTHROPIC_API_KEY', '').strip()
        self.api_key = api_key
        self.client = None
        self._cached_models = None
        self._client_api_key = None
        if ANTHROPIC_AVAILABLE and api_key:
            self.client = import_module("anthropic").Anthropic(api_key=api_key)
            self._client_api_key = api_key
    
    def _convert_messages_to_api_format(self, messages: List[ChatMessage]) -> List[Dict]:
        """Convert ChatMessage objects to Anthropic API format"""
        api_messages = []
        
        for msg in messages:
            if msg.role == "system":
                continue  # System messages handled separately
            
            content = []
            
            # Add text content
            if msg.content:
                content.append({
                    "type": "text",
                    "text": msg.content
                })
            
            # Add images (only for user messages)
            if msg.role == "user" and msg.images:
                for img_data in msg.images:
                    content.append({
                        "type": "image",
                        "source": {
                            "type": "base64",
                            "media_type": "image/jpeg",
                            "data": img_data
                        }
                    })
            
            api_messages.append({
                "role": msg.role,
                "content": content if len(content) > 1 or msg.images else msg.content
            })
        
        return api_messages
    
    def send_message(
        self,
        messages: List[ChatMessage],
        system_prompt: str = "",
        max_tokens: int = 1000000,
        temperature: float = 0.7,
        on_chunk: Optional[Callable[[str], None]] = None
    ) -> str:
        """Send messages to Claude and get response"""
        if not self.client or getattr(self, '_client_api_key', None) != self.api_key:
            if ANTHROPIC_AVAILABLE and self.api_key:
                self.client = import_module("anthropic").Anthropic(api_key=self.api_key)
                self._client_api_key = self.api_key
            else:
                raise ValueError("Anthropic client not initialized. Check API key.")
        
        api_messages = self._convert_messages_to_api_format(messages)
        
        try:
            if on_chunk:
                # Streaming response
                full_response = ""
                with self.client.messages.stream(
                    model=messages[0].model if (messages and hasattr(messages[0], 'model')) else "claude-3-5-haiku-20241022",
                    messages=api_messages,
                    system=system_prompt if system_prompt else None,
                    max_tokens=max_tokens,
                    temperature=temperature,
                ) as stream:
                    for text in stream.text_stream:
                        full_response += text
                        on_chunk(text)
                return full_response
            else:
                # Non-streaming response
                response = self.client.messages.create(
                    model="claude-3-5-haiku-20241022",  # Will be overridden by settings
                    messages=api_messages,
                    system=system_prompt if system_prompt else None,
                    max_tokens=max_tokens,
                    temperature=temperature,
                )
                return response.content[0].text
        except import_module("anthropic").APIConnectionError:
            raise ConnectionError("Failed to connect to Anthropic API. Check your internet connection.")
        except import_module("anthropic").AuthenticationError:
            raise ValueError("Invalid API key. Please check your Anthropic API key.")
        except import_module("anthropic").RateLimitError:
            raise RuntimeError("Rate limit exceeded. Please wait before sending more messages.")
        except Exception as e:
            raise RuntimeError(f"API error: {str(e)}")
    
    def send_message_with_model(
        self,
        messages: List[ChatMessage],
        model: str,
        system_prompt: str = "",
        max_tokens: int = 4096,
        temperature: float = 0.7,
        on_chunk: Optional[Callable[[str], None]] = None
    ) -> str:
        """Send messages with specific model"""
        if not self.client:
            raise ValueError("Anthropic client not initialized. Check API key.")
        
        api_messages = self._convert_messages_to_api_format(messages)
        
        try:
            if on_chunk:
                # Streaming response
                full_response = ""
                with self.client.messages.stream(
                    model=model,
                    messages=api_messages,
                    system=system_prompt if system_prompt else None,
                    max_tokens=max_tokens,
                    temperature=temperature,
                ) as stream:
                    for text in stream.text_stream:
                        full_response += text
                        on_chunk(text)
                return full_response
            else:
                # Non-streaming response
                response = self.client.messages.create(
                    model=model,
                    messages=api_messages,
                    system=system_prompt if system_prompt else None,
                    max_tokens=max_tokens,
                    temperature=temperature,
                )
                return response.content[0].text
        except import_module("anthropic").APIConnectionError:
            raise ConnectionError("Failed to connect to Anthropic API.")
        except import_module("anthropic").AuthenticationError:
            raise ValueError("Invalid API key.")
        except import_module("anthropic").RateLimitError:
            raise RuntimeError("Rate limit exceeded.")
        except Exception as e:
            raise RuntimeError(f"API error: {str(e)}")
    
    def get_available_models(self) -> List[str]:
        """Get list of available Claude models from API"""
        if self._cached_models:
            return self._cached_models.copy()
        
        if not self.client:
            return self.DEFAULT_MODELS.copy()
        
        try:
            # Fetch models from Anthropic API (beta endpoint)
            models = []
            page = self.client.beta.models.list(limit=100)
            for model in page.data:
                models.append(model.id)
            
            if models:
                # Sort to put newer/preferred models first
                models.sort(reverse=True)
                self._cached_models = models
                return models
        except Exception as e:
            print(f"Could not fetch models from API: {e}")
        
        return self.DEFAULT_MODELS.copy()
    
    def send_message_stream(
        self,
        messages: List[Dict],
        system_prompt: str = "",
        max_tokens: int = 1000000,
        temperature: float = 0.7,
        top_p: float = 1.0,
        top_k: int = 0,
        images: Optional[List[str]] = None,
        model: Optional[str] = None
    ) -> Iterator[str]:
        """Send messages and stream the response"""
        if not self.client or getattr(self, '_client_api_key', None) != self.api_key:
            # Reinitialize client if API key was updated
            if ANTHROPIC_AVAILABLE and self.api_key:
                self.client = import_module("anthropic").Anthropic(api_key=self.api_key)
                self._client_api_key = self.api_key
            else:
                raise ValueError("Anthropic client not initialized. Check API key.")
        
        # Use provided model or default
        model_name = model or "claude-sonnet-4-20250514"
        
        # Convert messages format if needed (handle both dict and ChatMessage)
        raw_messages = []
        for msg in messages:
            if isinstance(msg, dict):
                role = msg.get('role', 'user')
                content = msg.get('content', '')
            elif isinstance(msg, ChatMessage):
                role = msg.role
                content = msg.content
            else:
                continue
            if role == "system":
                continue
            raw_messages.append({"role": role, "content": content})

        # Coalesce consecutive same-role messages to satisfy Anthropic alternating-role validation
        def _to_blocks(c: Any) -> List[Dict[str, Any]]:
            if isinstance(c, list):
                return list(c)
            if isinstance(c, str) and c:
                return [{"type": "text", "text": c}]
            return []

        api_messages = []
        for item in raw_messages:
            if api_messages and api_messages[-1].get('role') == item['role']:
                prev_c = api_messages[-1].get('content', '')
                cur_c = item.get('content', '')
                if isinstance(prev_c, str) and isinstance(cur_c, str):
                    if prev_c and cur_c:
                        api_messages[-1]['content'] = f"{prev_c}\n\n{cur_c}"
                    else:
                        api_messages[-1]['content'] = prev_c or cur_c
                else:
                    api_messages[-1]['content'] = _to_blocks(prev_c) + _to_blocks(cur_c)
            else:
                api_messages.append(item)
        
        # Add images to the last user message if provided
        if images and api_messages:
            for i in range(len(api_messages) - 1, -1, -1):
                if api_messages[i].get('role') == 'user':
                    content = api_messages[i].get('content', '')
                    new_content = []
                    
                    # Add text content
                    if isinstance(content, str):
                        new_content.append({"type": "text", "text": content})
                    elif isinstance(content, list):
                        new_content.extend(content)
                    
                    # Add images
                    for img_data in images:
                        new_content.append({
                            "type": "image",
                            "source": {
                                "type": "base64",
                                "media_type": "image/jpeg",
                                "data": img_data
                            }
                        })
                    
                    api_messages[i]['content'] = new_content
                    break
        
        try:
            # Clamp max_tokens to valid per-model Anthropic output range
            model_lower = (model_name or "").lower()
            max_cap = 64000 if any(
                tag in model_lower for tag in ('claude-3-7', 'claude-sonnet-4', 'claude-opus-4', 'claude-4')
            ) else 8192
            safe_max_tokens = max(1, min(int(max_tokens or max_cap), max_cap))
            # Build kwargs for the API call
            stream_kwargs = {
                "model": model_name,
                "messages": api_messages,
                "system": system_prompt if system_prompt else import_module("anthropic").NOT_GIVEN,
                "max_tokens": safe_max_tokens,
                "temperature": temperature,
            }
            
            # Add top_p if not default (Anthropic uses 'top_p')
            if top_p < 1.0:
                stream_kwargs["top_p"] = top_p
            
            # Add top_k if set (Anthropic uses 'top_k')
            if top_k > 0:
                stream_kwargs["top_k"] = top_k
            
            with self.client.messages.stream(**stream_kwargs) as stream:
                for text in stream.text_stream:
                    yield text
        except import_module("anthropic").APIConnectionError:
            raise ConnectionError("Failed to connect to Anthropic API.")
        except import_module("anthropic").AuthenticationError:
            raise ValueError("Invalid API key.")
        except import_module("anthropic").RateLimitError:
            raise RuntimeError("Rate limit exceeded.")
        except Exception as e:
            raise RuntimeError(f"API error: {str(e)}")
    
    def encode_image_for_api(self, image, max_size: int = 512) -> Optional[str]:
        """Encode a PIL Image for the API"""
        if not PIL_AVAILABLE:
            return None
        
        try:
            from io import BytesIO
            
            # Ensure RGB mode
            if image.mode in ('RGBA', 'P'):
                image = image.convert('RGB')
            
            # Resize if needed
            if image.size[0] > max_size or image.size[1] > max_size:
                image.thumbnail((max_size, max_size), Image.Resampling.LANCZOS)
            
            # Encode to base64
            buffer = BytesIO()
            image.save(buffer, format='JPEG', quality=85)
            return base64.b64encode(buffer.getvalue()).decode('utf-8')
        except Exception as e:
            print(f"Error encoding image: {e}")
            return None
    
    def test_connection(self) -> tuple[bool, str]:
        """Test API connection with a simple request"""
        if not ANTHROPIC_AVAILABLE:
            return False, "Anthropic library not installed"
        
        if not self.api_key:
            return False, "API key not configured"
        
        if not self.client or getattr(self, '_client_api_key', None) != self.api_key:
            self.client = import_module("anthropic").Anthropic(api_key=self.api_key)
            self._client_api_key = self.api_key

        try:
            # Simple test message
            response = self.client.messages.create(
                model=self.DEFAULT_MODELS[0],
                messages=[{"role": "user", "content": "Hi"}],
                max_tokens=10
            )
            return True, "Connection successful!"
        except import_module("anthropic").AuthenticationError:
            return False, "Invalid API key"
        except import_module("anthropic").APIConnectionError:
            return False, "Could not connect to API"
        except Exception as e:
            return False, f"Error: {str(e)}"


# =============================================================================
# Google Gemini Client Implementation
# =============================================================================

class GeminiClient(LLMClient):
    """Google Gemini API client"""
    
    DEFAULT_MODELS = [
        "gemini-2.5-flash",
        "gemini-2.5-pro",
        "gemini-2.0-flash",
        "gemini-1.5-pro",
        "gemini-1.5-flash",
    ]
    
    def __init__(self, api_key: str = ""):
        api_key = (api_key or "").strip() or (
            os.getenv('GEMINI_API_KEY', '') or os.getenv('GOOGLE_API_KEY', '')
        ).strip()
        self.api_key = api_key
        self.client = None
        self._cached_models = None
        self._client_api_key = None
        if GEMINI_AVAILABLE and api_key:
            self.client = import_module("google.genai").Client(api_key=api_key)
            self._client_api_key = api_key
    
    def _convert_messages_to_api_format(self, messages: List[ChatMessage]) -> List[Dict]:
        """Convert ChatMessage objects to Gemini API format"""
        api_messages = []
        
        for msg in messages:
            if msg.role == "system":
                continue  # System messages handled separately
            
            # Gemini uses "user" and "model" roles
            role = "model" if msg.role == "assistant" else "user"
            
            parts = []
            if msg.content:
                parts.append({"text": msg.content})
            
            # Add images if present
            if msg.role == "user" and msg.images:
                for img_data in msg.images:
                    parts.append({
                        "inline_data": {
                            "mime_type": "image/jpeg",
                            "data": img_data
                        }
                    })
            
            api_messages.append({
                "role": role,
                "parts": parts
            })
        
        return api_messages
    
    def send_message(
        self,
        messages: List[ChatMessage],
        system_prompt: str = "",
        max_tokens: int = 1000000,
        temperature: float = 0.7,
        top_p: float = 1.0,
        top_k: int = 0,
        on_chunk: Optional[Callable[[str], None]] = None
    ) -> str:
        """Send messages to Gemini and get response"""
        if not self.client or getattr(self, '_client_api_key', None) != self.api_key:
            if GEMINI_AVAILABLE and self.api_key:
                self.client = import_module("google.genai").Client(api_key=self.api_key)
                self._client_api_key = self.api_key
            else:
                raise ValueError("Gemini client not initialized. Check API key.")
        
        api_messages = self._convert_messages_to_api_format(messages)
        
        # Build generation config with per-model output token limits
        model_lower = "gemini-2.5-flash"
        max_cap = 65536 if any(tag in model_lower for tag in ('2.5', '3', 'gemini-3')) else 8192
        safe_max_tokens = max(1, min(int(max_tokens or max_cap), max_cap))
        gen_config = {
            "max_output_tokens": safe_max_tokens,
            "temperature": temperature,
        }
        if top_p < 1.0:
            gen_config["top_p"] = top_p
        if top_k > 0:
            gen_config["top_k"] = top_k
        
        try:
            if on_chunk:
                # Streaming response
                full_response = ""
                response = self.client.models.generate_content_stream(
                    model="gemini-2.5-flash",  # Will be overridden
                    contents=api_messages,
                    config=import_module("google.genai").types.GenerateContentConfig(
                        system_instruction=system_prompt if system_prompt else None,
                        **gen_config
                    )
                )
                for chunk in response:
                    if chunk.text:
                        full_response += chunk.text
                        on_chunk(chunk.text)
                return full_response
            else:
                # Non-streaming response
                response = self.client.models.generate_content(
                    model="gemini-2.5-flash",
                    contents=api_messages,
                    config=import_module("google.genai").types.GenerateContentConfig(
                        system_instruction=system_prompt if system_prompt else None,
                        **gen_config
                    )
                )
                return response.text
        except Exception as e:
            raise RuntimeError(f"Gemini API error: {str(e)}")
    
    def get_available_models(self) -> List[str]:
        """Get list of available Gemini models from API"""
        if self._cached_models:
            return self._cached_models.copy()
        
        if not self.client:
            return self.DEFAULT_MODELS.copy()
        
        try:
            # Fetch models from Gemini API
            models = []
            for m in self.client.models.list():
                for action in (getattr(m, 'supported_actions', None) or []):
                    if action == "generateContent":
                        # Extract just the model name (remove 'models/' prefix if present)
                        model_name = m.name
                        if model_name.startswith("models/"):
                            model_name = model_name[7:]
                        models.append(model_name)
                        break
            
            if models:
                # Sort to put newer/preferred models first
                models.sort(reverse=True)
                self._cached_models = models
                return models
        except Exception as e:
            print(f"Could not fetch models from Gemini API: {e}")
        
        return self.DEFAULT_MODELS.copy()
    
    def send_message_stream(
        self,
        messages: List[Dict],
        system_prompt: str = "",
        max_tokens: int = 1000000,
        temperature: float = 0.7,
        top_p: float = 1.0,
        top_k: int = 0,
        images: Optional[List[str]] = None,
        model: Optional[str] = None
    ) -> Iterator[str]:
        """Send messages and stream the response"""
        if not self.client or getattr(self, '_client_api_key', None) != self.api_key:
            # Reinitialize client if API key was updated
            if GEMINI_AVAILABLE and self.api_key:
                self.client = import_module("google.genai").Client(api_key=self.api_key)
                self._client_api_key = self.api_key
            else:
                raise ValueError("Gemini client not initialized. Check API key.")
        
        # Use provided model or default
        model_name = model or "gemini-2.5-flash"
        
        # Convert messages format
        api_contents = []
        for msg in messages:
            if isinstance(msg, dict):
                role = "model" if msg.get('role') == 'assistant' else "user"
                content = msg.get('content', '')
                parts = [{"text": content}] if isinstance(content, str) else content
                api_contents.append({"role": role, "parts": parts})
            elif isinstance(msg, ChatMessage):
                role = "model" if msg.role == "assistant" else "user"
                api_contents.append({"role": role, "parts": [{"text": msg.content}]})
        
        # Add images to the last user message if provided
        if images and api_contents:
            for i in range(len(api_contents) - 1, -1, -1):
                if api_contents[i].get('role') == 'user':
                    for img_data in images:
                        api_contents[i]['parts'].append({
                            "inline_data": {
                                "mime_type": "image/jpeg",
                                "data": img_data
                            }
                        })
                    break
        
        # Build generation config with per-model output token limits
        model_lower = (model_name or "").lower()
        max_cap = 65536 if any(tag in model_lower for tag in ('2.5', '3', 'gemini-3')) else 8192
        safe_max_tokens = max(1, min(int(max_tokens or max_cap), max_cap))
        gen_config = {
            "max_output_tokens": safe_max_tokens,
            "temperature": temperature,
        }
        if top_p < 1.0:
            gen_config["top_p"] = top_p
        if top_k > 0:
            gen_config["top_k"] = top_k
        
        try:
            # Ensure model name has correct format
            if not model_name.startswith("models/"):
                full_model_name = f"models/{model_name}"
            else:
                full_model_name = model_name
            
            response = self.client.models.generate_content_stream(
                model=full_model_name,
                contents=api_contents,
                config=import_module("google.genai").types.GenerateContentConfig(
                    system_instruction=system_prompt if system_prompt else None,
                    **gen_config
                )
            )
            for chunk in response:
                if hasattr(chunk, 'text') and chunk.text:
                    yield chunk.text
                elif hasattr(chunk, 'parts'):
                    for part in chunk.parts:
                        if hasattr(part, 'text') and part.text:
                            yield part.text
        except Exception as e:
            raise RuntimeError(f"Gemini API error: {str(e)}")
    
    def encode_image_for_api(self, image, max_size: int = 512) -> Optional[str]:
        """Encode a PIL Image for the API"""
        if not PIL_AVAILABLE:
            return None
        
        try:
            from io import BytesIO
            
            # Ensure RGB mode
            if image.mode in ('RGBA', 'P'):
                image = image.convert('RGB')
            
            # Resize if needed
            if image.size[0] > max_size or image.size[1] > max_size:
                image.thumbnail((max_size, max_size), Image.Resampling.LANCZOS)
            
            # Encode to base64
            buffer = BytesIO()
            image.save(buffer, format='JPEG', quality=85)
            return base64.b64encode(buffer.getvalue()).decode('utf-8')
        except Exception as e:
            print(f"Error encoding image: {e}")
            return None
    
    def test_connection(self) -> tuple[bool, str]:
        """Test API connection with a simple request"""
        if not GEMINI_AVAILABLE:
            return False, "Google GenAI library not installed"
        
        if not self.api_key:
            return False, "API key not configured"
        
        if not self.client or getattr(self, '_client_api_key', None) != self.api_key:
            self.client = import_module("google.genai").Client(api_key=self.api_key)
            self._client_api_key = self.api_key

        try:
            response = self.client.models.generate_content(
                model=self.DEFAULT_MODELS[0],
                contents="Hi"
            )
            return True, "Connection successful!"
        except Exception as e:
            return False, f"Error: {str(e)}"


# =============================================================================
# Ollama Client Implementation
# =============================================================================

class OllamaClient(LLMClient):
    """Ollama local LLM client"""
    
    DEFAULT_MODELS = [
        "llama3.2",
        "llama3.1",
        "mistral",
        "codellama",
        "phi3",
    ]
    
    def __init__(self, base_url: str = "http://localhost:11434"):
        self.base_url = _normalize_ollama_url(base_url)
        self.api_key = ""  # Not used but kept for interface compatibility
        self._cached_models = None
        self._ollama_client = None

        if OLLAMA_AVAILABLE:
            client_cls = getattr(import_module("ollama"), 'Client', None)
            if client_cls is not None:
                try:
                    self._ollama_client = client_cls(host=self.base_url)
                except Exception:
                    self._ollama_client = None

    def _get_client(self):
        """Return per-instance ollama.Client when supported, falling back to module."""
        if self._ollama_client is not None:
            return self._ollama_client
        if OLLAMA_AVAILABLE:
            client_cls = getattr(import_module("ollama"), 'Client', None)
            if client_cls is not None:
                try:
                    self._ollama_client = client_cls(host=self.base_url)
                    return self._ollama_client
                except Exception:
                    pass
        return import_module("ollama")
    
    def _convert_messages_to_api_format(self, messages: List[ChatMessage]) -> List[Dict]:
        """Convert ChatMessage objects to Ollama API format"""
        api_messages = []
        
        for msg in messages:
            message_dict = {
                "role": msg.role,
                "content": msg.content
            }
            
            # Add images if present (Ollama supports images for vision models)
            if msg.role == "user" and msg.images:
                message_dict["images"] = msg.images
            
            api_messages.append(message_dict)
        
        return api_messages
    
    def send_message(
        self,
        messages: List[ChatMessage],
        system_prompt: str = "",
        max_tokens: int = 1000000,
        temperature: float = 0.7,
        on_chunk: Optional[Callable[[str], None]] = None
    ) -> str:
        """Send messages to Ollama and get response"""
        if not OLLAMA_AVAILABLE:
            raise ValueError("Ollama library not installed. Install with: pip install ollama")
        
        api_messages = self._convert_messages_to_api_format(messages)
        
        # Add system message if provided
        if system_prompt:
            api_messages.insert(0, {"role": "system", "content": system_prompt})
        
        try:
            client = self._get_client()
            if on_chunk:
                # Streaming response
                full_response = ""
                stream = client.chat(
                    model="llama3.2",
                    messages=api_messages,
                    stream=True,
                    options={
                        "temperature": temperature,
                        "num_predict": max_tokens
                    }
                )
                for chunk in stream:
                    text = chunk.get('message', {}).get('content', '')
                    if text:
                        full_response += text
                        on_chunk(text)
                return full_response
            else:
                # Non-streaming response
                response = client.chat(
                    model="llama3.2",
                    messages=api_messages,
                    options={
                        "temperature": temperature,
                        "num_predict": max_tokens
                    }
                )
                return response.get('message', {}).get('content', '')
        except Exception as e:
            raise RuntimeError(f"Ollama error: {str(e)}")
    
    def get_available_models(self) -> List[str]:
        """Get list of available Ollama models from local server"""
        if self._cached_models:
            return self._cached_models.copy()
        
        if not OLLAMA_AVAILABLE:
            return self.DEFAULT_MODELS.copy()
        
        try:
            # Fetch models from local Ollama server
            models_response = self._get_client().list()
            models = []
            
            # Handle different response formats
            if hasattr(models_response, 'models'):
                for model in models_response.models:
                    model_name = model.model if hasattr(model, 'model') else str(model)
                    # Filter out embedding models
                    if 'embed' not in model_name.lower():
                        models.append(model_name)
            elif isinstance(models_response, dict) and 'models' in models_response:
                for model in models_response['models']:
                    model_name = model.get('name', model.get('model', str(model)))
                    if 'embed' not in model_name.lower():
                        models.append(model_name)
            
            if models:
                models.sort()
                self._cached_models = models
                return models
        except Exception as e:
            print(f"Could not fetch models from Ollama: {e}")
        
        return self.DEFAULT_MODELS.copy()
    
    def send_message_stream(
        self,
        messages: List[Dict],
        system_prompt: str = "",
        max_tokens: int = 1000000,
        temperature: float = 0.7,
        top_p: float = 1.0,
        top_k: int = 0,
        images: Optional[List[str]] = None,
        model: Optional[str] = None
    ) -> Iterator[str]:
        """Send messages and stream the response"""
        if not OLLAMA_AVAILABLE:
            raise ValueError("Ollama library not installed. Install with: pip install ollama")
        
        # Use provided model or default
        model_name = model or "llama3.2"
        
        # Convert messages format
        api_messages = []
        if system_prompt:
            api_messages.append({"role": "system", "content": system_prompt})
        
        for msg in messages:
            if isinstance(msg, dict):
                api_messages.append(dict(msg))
            elif isinstance(msg, ChatMessage):
                api_messages.append({"role": msg.role, "content": msg.content})
        
        # Add images to the last user message if provided
        if images and api_messages:
            for i in range(len(api_messages) - 1, -1, -1):
                if api_messages[i].get('role') == 'user':
                    api_messages[i]['images'] = images
                    break
        
        # Build options
        options = {
            "temperature": temperature,
            "num_predict": max_tokens,
        }
        if top_p < 1.0:
            options["top_p"] = top_p
        if top_k > 0:
            options["top_k"] = top_k
        
        try:
            stream = self._get_client().chat(
                model=model_name,
                messages=api_messages,
                stream=True,
                options=options
            )
            for chunk in stream:
                text = chunk.get('message', {}).get('content', '')
                if text:
                    yield text
        except Exception as e:
            raise RuntimeError(f"Ollama error: {str(e)}")
    
    def encode_image_for_api(self, image, max_size: int = 512) -> Optional[str]:
        """Encode a PIL Image for the API"""
        if not PIL_AVAILABLE:
            return None
        
        try:
            from io import BytesIO
            
            # Ensure RGB mode
            if image.mode in ('RGBA', 'P'):
                image = image.convert('RGB')
            
            # Resize if needed
            if image.size[0] > max_size or image.size[1] > max_size:
                image.thumbnail((max_size, max_size), Image.Resampling.LANCZOS)
            
            # Encode to base64
            buffer = BytesIO()
            image.save(buffer, format='JPEG', quality=85)
            return base64.b64encode(buffer.getvalue()).decode('utf-8')
        except Exception as e:
            print(f"Error encoding image: {e}")
            return None
    
    def test_connection(self) -> tuple[bool, str]:
        """Test connection to Ollama server"""
        if not OLLAMA_AVAILABLE:
            return False, "Ollama library not installed. Install with: pip install ollama"
        
        try:
            # Try to list models as a connection test
            models = self._get_client().list()
            model_count = 0
            if hasattr(models, 'models'):
                model_count = len(models.models)
            elif isinstance(models, dict) and 'models' in models:
                model_count = len(models['models'])
            
            if model_count > 0:
                return True, f"Connected! Found {model_count} model(s)."
            else:
                return True, "Connected, but no models installed. Run 'ollama pull <model>' to download models."
        except Exception as e:
            error_msg = str(e)
            if "connection" in error_msg.lower() or "refused" in error_msg.lower():
                return False, "Could not connect to Ollama. Is it running? Start with 'ollama serve'"
            return False, f"Error: {error_msg}"


# =============================================================================
# DeepSeek Client
# =============================================================================

class DeepSeekClient(LLMClient):
    """Client for DeepSeek API (using OpenAI-compatible interface)"""
    
    DEFAULT_MODELS = [
        "deepseek-chat",
        "deepseek-reasoner",
    ]
    
    def __init__(self, api_key: str = ""):
        api_key = (api_key or "").strip() or os.getenv('DEEPSEEK_API_KEY', '').strip()
        self.api_key = api_key
        self.client = None
        self._cached_models = []
        self._client_api_key = None
        
        if OPENAI_AVAILABLE and api_key:
            try:
                self.client = import_module("openai").OpenAI(api_key=api_key, base_url="https://api.deepseek.com")
                self._client_api_key = api_key
            except Exception as e:
                print(f"Error initializing DeepSeek client: {e}")
    
    def _convert_messages_to_api_format(self, messages: List[ChatMessage]) -> List[Dict]:
        """Convert ChatMessage objects to DeepSeek API format"""
        api_messages = []
        for msg in messages:
            content = []
            
            # Add text content
            if msg.content:
                content.append({
                    "type": "text",
                    "text": msg.content
                })
            
            # Add images if present (DeepSeek supports vision)
            if msg.images:
                for img_b64 in msg.images:
                    content.append({
                        "type": "image_url",
                        "image_url": {
                            "url": f"data:image/jpeg;base64,{img_b64}"
                        }
                    })
            
            api_messages.append({
                "role": msg.role,
                "content": content if len(content) > 1 else msg.content
            })
        
        return api_messages
    
    def send_message(
        self,
        messages: List[ChatMessage],
        system_prompt: str = "",
        max_tokens: int = 1000000,
        temperature: float = 0.7,
        on_chunk: Optional[Callable[[str], None]] = None
    ) -> str:
        """Send a message and get a response"""
        if not self.client or getattr(self, '_client_api_key', None) != self.api_key:
            if OPENAI_AVAILABLE and self.api_key:
                self.client = import_module("openai").OpenAI(api_key=self.api_key, base_url="https://api.deepseek.com")
                self._client_api_key = self.api_key
            else:
                raise ValueError("DeepSeek client not initialized. Check API key.")
        
        api_messages = self._convert_messages_to_api_format(messages)
        
        # Add system prompt as first message if provided
        if system_prompt:
            api_messages.insert(0, {"role": "system", "content": system_prompt})
        
        try:
            if on_chunk:
                # Streaming response
                full_response = ""
                stream = self.client.chat.completions.create(
                    model=self.settings.model if hasattr(self, 'settings') else "deepseek-chat",
                    messages=api_messages,
                    max_tokens=max_tokens,
                    temperature=temperature,
                    stream=True
                )
                for chunk in stream:
                    if chunk.choices and chunk.choices[0].delta and chunk.choices[0].delta.content:
                        text = chunk.choices[0].delta.content
                        full_response += text
                        on_chunk(text)
                return full_response
            else:
                # Non-streaming response
                response = self.client.chat.completions.create(
                    model=self.settings.model if hasattr(self, 'settings') else "deepseek-chat",
                    messages=api_messages,
                    max_tokens=max_tokens,
                    temperature=temperature
                )
                return response.choices[0].message.content
        except Exception as e:
            error_msg = str(e)
            if "authentication" in error_msg.lower() or "api_key" in error_msg.lower():
                raise ValueError("Invalid API key. Please check your DeepSeek API key.")
            elif "rate_limit" in error_msg.lower():
                raise RuntimeError("Rate limit exceeded. Please wait before sending more messages.")
            else:
                raise RuntimeError(f"DeepSeek API error: {error_msg}")
    
    def get_available_models(self) -> List[str]:
        """Get list of available DeepSeek models"""
        # DeepSeek doesn't provide a models endpoint, return static list
        return self.DEFAULT_MODELS.copy()
    
    def send_message_stream(
        self,
        messages: List[Dict],
        system_prompt: str = "",
        max_tokens: int = 1000000,
        temperature: float = 0.7,
        top_p: float = 1.0,
        top_k: int = 0,
        images: Optional[List[str]] = None,
        model: Optional[str] = None,
        on_reasoning_chunk: Optional[Callable[[str], None]] = None,
        stream_meta: Optional[Dict[str, Any]] = None,
        **kwargs,
    ) -> Iterator[str]:
        """Send messages and stream the response"""
        if not self.client or getattr(self, '_client_api_key', None) != self.api_key:
            # Reinitialize client if API key was updated
            if OPENAI_AVAILABLE and self.api_key:
                self.client = import_module("openai").OpenAI(api_key=self.api_key, base_url="https://api.deepseek.com")
                self._client_api_key = self.api_key
            else:
                raise ValueError("DeepSeek client not initialized.")
        
        model_name = model or "deepseek-chat"
        is_reasoner = "reasoner" in (model_name or "").lower()
        
        # Build messages
        api_messages = []
        if system_prompt:
            api_messages.append({"role": "system", "content": system_prompt})
        
        for msg in messages:
            content = msg.get('content', '')
            if isinstance(content, list):
                content = "\n".join(
                    part.get('text', '') for part in content
                    if isinstance(part, dict) and part.get('type') == 'text'
                )
            api_messages.append({
                'role': msg.get('role', 'user'),
                'content': str(content or '')
            })

        # DeepSeek chat/reasoner endpoints are text-only and reject image_url parts with HTTP 400
        
        reasoning_parts: List[str] = []
        last_finish_reason: Optional[str] = None
        if isinstance(stream_meta, dict):
            stream_meta.setdefault("finish_reason", None)
            stream_meta.setdefault("reasoning_chars", 0)
            stream_meta.setdefault("reasoning_text", "")

        stream = None
        try:
            max_cap = 65536 if is_reasoner else 8192
            safe_max_tokens = max(1, min(int(max_tokens or max_cap), max_cap))
            create_kwargs: Dict[str, Any] = {
                "model": model_name,
                "messages": api_messages,
                "max_tokens": safe_max_tokens,
                "stream": True,
            }
            if not is_reasoner:
                create_kwargs["temperature"] = temperature
                create_kwargs["top_p"] = top_p

            stream = self.client.chat.completions.create(**create_kwargs)
            for chunk in stream:
                choices = getattr(chunk, "choices", None) or []
                if not choices:
                    continue
                choice = choices[0]
                fr = getattr(choice, "finish_reason", None)
                if fr:
                    last_finish_reason = str(fr)
                delta = getattr(choice, "delta", None)
                if not delta:
                    continue

                r_text = getattr(delta, "reasoning_content", None)
                if r_text:
                    r_str = str(r_text)
                    reasoning_parts.append(r_str)
                    if isinstance(stream_meta, dict):
                        stream_meta["reasoning_chars"] = stream_meta.get("reasoning_chars", 0) + len(r_str)
                        stream_meta["reasoning_text"] = "".join(reasoning_parts)
                    if on_reasoning_chunk is not None:
                        on_reasoning_chunk(r_str)

                c_text = getattr(delta, "content", None)
                if c_text:
                    yield str(c_text)
        except Exception as e:
            raise RuntimeError(f"DeepSeek error: {str(e)}")
        finally:
            if stream is not None:
                close_fn = getattr(stream, 'close', None)
                if callable(close_fn):
                    try:
                        close_fn()
                    except Exception:
                        pass
            if isinstance(stream_meta, dict):
                stream_meta["finish_reason"] = last_finish_reason
                stream_meta["reasoning_chars"] = sum(len(x) for x in reasoning_parts)
                stream_meta["reasoning_text"] = "".join(reasoning_parts)
    
    def test_connection(self) -> tuple[bool, str]:
        """Test connection to DeepSeek API"""
        if not OPENAI_AVAILABLE:
            return False, "OpenAI library not installed. Install with: pip install openai"
        
        if not self.api_key:
            return False, "No API key provided."
        
        if not self.client or getattr(self, '_client_api_key', None) != self.api_key:
            self.client = import_module("openai").OpenAI(api_key=self.api_key, base_url="https://api.deepseek.com")
            self._client_api_key = self.api_key

        try:
            # Make a minimal test request
            response = self.client.chat.completions.create(
                model="deepseek-chat",
                messages=[{"role": "user", "content": "test"}],
                max_tokens=5
            )
            return True, "Connected successfully!"
        except Exception as e:
            error_msg = str(e)
            if "authentication" in error_msg.lower() or "api_key" in error_msg.lower():
                return False, "Invalid API key."
            else:
                return False, f"Error: {error_msg}"


# =============================================================================
# ConPTY / PTY helpers for CliClient
# =============================================================================

if sys.platform == 'win32':
    import ctypes
    import ctypes.wintypes as _wt

    class _WinPTYStream:
        """File-like read/write wrapper around a Win32 pipe HANDLE.

        Intentionally chunk-based: read_chunk() returns whatever bytes
        arrive in a single ReadFile call, decoded to str.  This avoids
        blocking on \\n, which TUI tools (e.g. gh copilot chat) never
        emit for cursor-positioned response text.
        """

        _READ_BUF = 4096  # bytes per ReadFile call

        def __init__(self, k32, handle: '_wt.HANDLE', mode: str):
            self._k32    = k32
            self._handle = handle
            self._mode   = mode  # 'r' or 'w'

        def write(self, text: str) -> int:
            if not self._handle:
                raise OSError('PTY stream is closed')
            data    = text.encode('utf-8')
            written = _wt.DWORD(0)
            self._k32.WriteFile(self._handle, data, len(data),
                                ctypes.byref(written), None)
            return written.value

        def flush(self):
            pass  # WriteFile to a pipe is synchronous

        def read_chunk(self) -> str:
            """Block until data arrives; decode and return as str.
            Returns '' on EOF or error.
            """
            if not self._handle:
                return ''
            buf   = ctypes.create_string_buffer(self._READ_BUF)
            nread = _wt.DWORD(0)
            ok = self._k32.ReadFile(self._handle, buf, self._READ_BUF,
                                    ctypes.byref(nread), None)
            if not ok or nread.value == 0:
                return ''
            return buf.raw[:nread.value].decode('utf-8', errors='replace')

    class _WinPTY:
        """Minimal Windows ConPTY wrapper using ctypes only.

        Requires Windows 10 version 1809 (build 17763) or later.
        Gives the child process a real pseudo-terminal so that interactive
        TUI tools (e.g. 'gh copilot chat') see isatty(stdout)==True and
        remain line-buffered / streaming.
        """

        def __init__(self, command: str, cols: int = 220, rows: int = 50):
            import os as _os
            import subprocess as _sp
            tokens = _tokenize_and_validate_cli_command(command)
            k32 = ctypes.WinDLL('kernel32', use_last_error=True)

            # ── Structures ────────────────────────────────────────────────
            class _STARTUPINFOW(ctypes.Structure):
                _fields_ = [
                    ('cb',             _wt.DWORD ), ('lpReserved',    _wt.LPWSTR),
                    ('lpDesktop',      _wt.LPWSTR), ('lpTitle',       _wt.LPWSTR),
                    ('dwX',            _wt.DWORD ), ('dwY',           _wt.DWORD ),
                    ('dwXSize',        _wt.DWORD ), ('dwYSize',       _wt.DWORD ),
                    ('dwXCountChars',  _wt.DWORD ), ('dwYCountChars', _wt.DWORD ),
                    ('dwFillAttribute',_wt.DWORD ), ('dwFlags',       _wt.DWORD ),
                    ('wShowWindow',    _wt.WORD  ), ('cbReserved2',   _wt.WORD  ),
                    ('lpReserved2',    _wt.LPBYTE), ('hStdInput',     _wt.HANDLE),
                    ('hStdOutput',     _wt.HANDLE), ('hStdError',     _wt.HANDLE),
                ]

            class _STARTUPINFOEXW(ctypes.Structure):
                _fields_ = [
                    ('StartupInfo',    _STARTUPINFOW),
                    ('lpAttributeList', ctypes.c_void_p),
                ]

            class _PROCESS_INFORMATION(ctypes.Structure):
                _fields_ = [
                    ('hProcess',    _wt.HANDLE), ('hThread',    _wt.HANDLE),
                    ('dwProcessId', _wt.DWORD ), ('dwThreadId', _wt.DWORD ),
                ]

            # ── Create two pipe pairs ─────────────────────────────────────
            # stdin  path: pty_in_write → [pipe] → pty_in_read  (PTY reads)
            # stdout path: pty_out_write → [PTY writes] → pty_out_read (we read)
            pty_in_read   = None
            pty_in_write  = None
            pty_out_read  = None
            pty_out_write = None
            hpc           = None
            attr_list_initialized = False
            attr_buf      = None
            try:
                _in_r, _in_w = _wt.HANDLE(), _wt.HANDLE()
                if not k32.CreatePipe(ctypes.byref(_in_r),
                                      ctypes.byref(_in_w), None, 0):
                    raise OSError(ctypes.get_last_error(), 'CreatePipe(stdin) failed')
                pty_in_read, pty_in_write = _in_r, _in_w

                _out_r, _out_w = _wt.HANDLE(), _wt.HANDLE()
                if not k32.CreatePipe(ctypes.byref(_out_r),
                                      ctypes.byref(_out_w), None, 0):
                    raise OSError(ctypes.get_last_error(), 'CreatePipe(stdout) failed')
                pty_out_read, pty_out_write = _out_r, _out_w

                # ── CreatePseudoConsole ───────────────────────────────────────
                # COORD is packed as c_uint32: low 16 bits = X (cols), high 16 = Y (rows)
                k32.CreatePseudoConsole.argtypes = [
                    ctypes.c_uint32,                          # COORD (by value)
                    _wt.HANDLE, _wt.HANDLE, _wt.DWORD,        # hInput, hOutput, dwFlags
                    ctypes.POINTER(_wt.HANDLE),                # phPC
                ]
                k32.CreatePseudoConsole.restype = ctypes.HRESULT
                _hpc = _wt.HANDLE()
                size_coord = ctypes.c_uint32((rows << 16) | (cols & 0xFFFF))
                hr = k32.CreatePseudoConsole(
                    size_coord, pty_in_read, pty_out_write, 0, ctypes.byref(_hpc))
                if hr != 0:
                    raise OSError(f'CreatePseudoConsole failed: hr={hr:#010x}')
                hpc = _hpc

                # Close the ends now owned by the PTY (must happen BEFORE CreateProcess)
                k32.CloseHandle(pty_in_read)
                pty_in_read = None
                k32.CloseHandle(pty_out_write)
                pty_out_write = None

                # ── PROC_THREAD_ATTRIBUTE_LIST ────────────────────────────────
                attr_size = ctypes.c_size_t(0)
                k32.InitializeProcThreadAttributeList(None, 1, 0,
                                                      ctypes.byref(attr_size))
                attr_buf = ctypes.create_string_buffer(attr_size.value)
                if not k32.InitializeProcThreadAttributeList(attr_buf, 1, 0,
                                                          ctypes.byref(attr_size)):
                    raise OSError(ctypes.get_last_error(), 'InitializeProcThreadAttributeList failed')
                attr_list_initialized = True
                PROC_THREAD_ATTRIBUTE_PSEUDOCONSOLE = 0x00020016
                if not k32.UpdateProcThreadAttribute(
                    attr_buf, 0,
                    PROC_THREAD_ATTRIBUTE_PSEUDOCONSOLE,
                    hpc,                          # lpValue = HPCON handle
                    ctypes.sizeof(_wt.HANDLE),    # cbSize
                    None, None,
                ):
                    raise OSError(ctypes.get_last_error(), 'UpdateProcThreadAttribute failed')

                # ── STARTUPINFOEXW ────────────────────────────────────────────
                si_ex = _STARTUPINFOEXW()
                si_ex.StartupInfo.cb = ctypes.sizeof(_STARTUPINFOEXW)
                si_ex.lpAttributeList = ctypes.cast(attr_buf, ctypes.c_void_p)

                # ── CreateProcessW ────────────────────────────────────────────
                EXTENDED_STARTUPINFO_PRESENT = 0x00080000
                CREATE_UNICODE_ENVIRONMENT   = 0x00000400
                env_dict = _os.environ.copy()
                env_dict['NO_COLOR'] = '1'
                env_dict['TERM']     = 'dumb'
                env_block = '\x00'.join(f'{k}={v}' for k, v in env_dict.items()) + '\x00\x00'
                env_wchar = ctypes.create_unicode_buffer(env_block)

                # Build properly escaped command line from validated tokens (never unvalidated string interpolation)
                cmd_line = _sp.list2cmdline(_build_safe_popen_args(tokens))

                pi = _PROCESS_INFORMATION()
                ok = k32.CreateProcessW(
                    None, cmd_line,
                    None, None,
                    False,
                    EXTENDED_STARTUPINFO_PRESENT | CREATE_UNICODE_ENVIRONMENT,
                    env_wchar, None,
                    ctypes.byref(si_ex),
                    ctypes.byref(pi),
                )
                k32.DeleteProcThreadAttributeList(attr_buf)
                attr_list_initialized = False
                if not ok:
                    raise OSError(ctypes.get_last_error(),
                                  f'CreateProcessW failed for: {command}')
                k32.CloseHandle(pi.hThread)
            except Exception:
                if attr_list_initialized and attr_buf is not None:
                    try:
                        k32.DeleteProcThreadAttributeList(attr_buf)
                    except Exception:
                        pass
                for h, closer in (
                    (hpc, k32.ClosePseudoConsole),
                    (pty_in_read, k32.CloseHandle),
                    (pty_in_write, k32.CloseHandle),
                    (pty_out_read, k32.CloseHandle),
                    (pty_out_write, k32.CloseHandle),
                ):
                    if h:
                        try:
                            closer(h)
                        except Exception:
                            pass
                raise

            self._k32       = k32
            self._hpc       = hpc
            self._hprocess  = pi.hProcess
            self._pid       = pi.dwProcessId
            self._in_write  = pty_in_write
            self._out_read  = pty_out_read
            self.stdin  = _WinPTYStream(k32, pty_in_write,  'w')
            self.stdout = _WinPTYStream(k32, pty_out_read,  'r')

        def poll(self):
            if not self._hprocess:
                return 0
            STILL_ACTIVE = 259
            ec = _wt.DWORD()
            if self._k32.GetExitCodeProcess(self._hprocess, ctypes.byref(ec)):
                return None if ec.value == STILL_ACTIVE else ec.value
            return 0

        def terminate(self):
            if not self._hprocess:
                return
            try:
                self._k32.TerminateProcess(self._hprocess, 1)
            except Exception:
                pass

        def wait(self, timeout=None):
            if not self._hprocess:
                return
            ms = int(timeout * 1000) if timeout is not None else 0xFFFFFFFF
            self._k32.WaitForSingleObject(self._hprocess, ms)

        def close(self):
            """Release all ConPTY and pipe handles."""
            for attr, closer in (
                ('_hpc',      self._k32.ClosePseudoConsole),
                ('_in_write', self._k32.CloseHandle),
                ('_out_read', self._k32.CloseHandle),
                ('_hprocess', self._k32.CloseHandle),
            ):
                h = getattr(self, attr, None)
                setattr(self, attr, None)
                if h:
                    try:
                        closer(h)
                    except Exception:
                        pass
            if getattr(self, 'stdin', None) is not None:
                self.stdin._handle = None
            if getattr(self, 'stdout', None) is not None:
                self.stdout._handle = None


# =============================================================================
# Antigravity CLI (agy) Provider Client & Helpers
# =============================================================================

_AGY_CLI_CACHE: Dict[str, Optional[str]] = {"value": None}


def find_antigravity_cli_command(refresh: bool = False) -> str:
    """Locate the Antigravity CLI (agy) executable, caching the result unless refresh=True."""
    if refresh or _AGY_CLI_CACHE["value"] is None:
        names = (
            ['agy.cmd', 'antigravity.cmd', 'agy.exe', 'antigravity.exe', 'agy', 'antigravity']
            if sys.platform == 'win32'
            else ['agy', 'antigravity']
        )
        _AGY_CLI_CACHE["value"] = find_cli_executable(
            names,
            env_vars=('ANTIGRAVITY_CLI_PATH', 'AGY_PATH'),
            exclude_basenames=('gemini', 'gemini.exe', 'gemini.cmd', 'gemini.bat'),
        )
    return _AGY_CLI_CACHE["value"] or ""


find_antigravity_cli_command.cache_clear = lambda: _AGY_CLI_CACHE.__setitem__("value", None)


def find_codex_cli_command(custom_path: str = "") -> str:
    """Locate the OpenAI Codex CLI executable from custom_path, env var, PATH, or standard dirs."""
    names = ['codex.cmd', 'codex.exe', 'codex'] if sys.platform == 'win32' else ['codex']
    return find_cli_executable(
        names,
        env_vars=('CODEX_CLI_PATH',),
        extra_paths=[custom_path] if custom_path else None,
    )


def launch_cli_auth_window():
    """Launch an independent terminal console window running agy signin."""
    try:
        cli_bin = find_antigravity_cli_command() or shutil.which("agy") or ""
        tokens = _tokenize_and_validate_cli_command(cli_bin)
        if sys.platform == 'win32':
            cmd_executable = shutil.which("cmd.exe") or "cmd.exe"
            subprocess.Popen(
                [cmd_executable, "/k", tokens[0], "signin"],
                shell=False,
                creationflags=getattr(subprocess, "CREATE_NEW_CONSOLE", 0),
            )
        else:
            subprocess.Popen([tokens[0], "signin"], shell=False)
        return True, "Launched CLI authentication window. Follow prompts in external console."
    except Exception as e:
        return False, f"Failed to launch terminal window: {e}"


_AGY_EFFORT_SUFFIXES = ('-low', '-medium', '-high', '-xhigh', '-max')


def _parse_agy_models_output(stdout_text: str) -> List[str]:
    """Parse stdout from `agy models` (either TSV/text lines or JSON) into model slugs."""
    if not stdout_text or not stdout_text.strip():
        return []
    text = stdout_text.strip()
    # Try JSON first in case future CLI versions emit JSON
    if text.startswith('[') or text.startswith('{'):
        try:
            data = json.loads(text)
            if isinstance(data, list):
                return [str(m.get('name', m)).strip() for m in data if m]
            if isinstance(data, dict):
                models = data.get('models', [])
                return [str(m.get('name', m)).strip() for m in models if m]
        except Exception:
            pass

    models: List[str] = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        lower = line.lower()
        if (lower.startswith('fetching ')
                or lower.startswith('available models')
                or lower.startswith('usage:')
                or lower.startswith('error:')
                or lower.startswith('flags:')
                or lower.startswith('---')):
            continue
        # `agy models` outputs: <model_slug>\t<Display Name>
        slug = line.split('\t')[0].split()[0].strip()
        if slug and re.match(r'^[a-zA-Z0-9._-]+$', slug):
            if slug not in models:
                models.append(slug)
    return models


def _terminate_process_cleanly(proc: subprocess.Popen) -> None:
    """Terminate a child Popen process (and its Windows process tree) cleanly."""
    stdin_pipe = getattr(proc, 'stdin', None)
    if stdin_pipe is not None:
        try:
            stdin_pipe.close()
        except Exception:
            pass
    try:
        if proc.poll() is None:
            if sys.platform == "win32" and getattr(proc, "pid", None):
                try:
                    subprocess.run(
                        ["taskkill", "/F", "/T", "/PID", str(proc.pid)],
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL,
                        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                        timeout=5,
                    )
                except Exception:
                    pass
            if proc.poll() is None:
                proc.terminate()
                try:
                    proc.wait(timeout=1.0)
                except Exception:
                    proc.kill()
                    try:
                        proc.wait(timeout=1.0)
                    except Exception:
                        pass
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass
    for pipe in (getattr(proc, 'stdout', None), getattr(proc, 'stderr', None)):
        if pipe is not None:
            try:
                pipe.close()
            except Exception:
                pass


def _build_agy_stream_cmd(
    executable: str,
    model_name: str = "",
    effort: str = "low",
    include_effort: bool = True,
) -> List[str]:
    """Build agy stream-json CLI command without passing prompt text in argv."""
    raw_cmd: List[str] = [
        executable,
        '--input-format', 'stream-json',
        '--output-format', 'stream-json',
        '--disable-slash-commands',
    ]
    clean_model = str(model_name or '').strip()
    if clean_model:
        raw_cmd.extend(['--model', clean_model])
        if include_effort and not clean_model.lower().endswith(_AGY_EFFORT_SUFFIXES):
            eff = str(effort or 'low').strip().lower()
            if eff not in ('low', 'medium', 'high', 'xhigh', 'max'):
                eff = 'low'
            raw_cmd.extend(['--effort', eff])
    return _build_safe_popen_args(raw_cmd)


def _stream_agy_process_once(
    cmd: List[str],
    prompt_input: str,
    timeout: float = 180.0,
    cancel_event: Optional[threading.Event] = None,
) -> Iterator[Tuple[str, Any]]:
    """Run one agy stream-json subprocess turn over stdin and yield ('chunk'|'done', payload)."""
    if cancel_event is not None and cancel_event.is_set():
        raise RuntimeError("Antigravity CLI generation cancelled.")

    popen_kwargs: Dict[str, Any] = {
        'stdin': subprocess.PIPE,
        'stdout': subprocess.PIPE,
        'stderr': subprocess.PIPE,
        'text': True,
        'encoding': 'utf-8',
        'errors': 'replace',
        'bufsize': 1,
    }
    if sys.platform == 'win32':
        popen_kwargs['creationflags'] = getattr(subprocess, 'CREATE_NO_WINDOW', 0)

    try:
        proc = subprocess.Popen(cmd, **popen_kwargs)
    except OSError as exc:
        if getattr(exc, 'winerror', None) == 206:
            raise RuntimeError(f"Antigravity CLI command line exceeded OS limit: {exc}") from exc
        if isinstance(exc, FileNotFoundError):
            raise RuntimeError(f"Antigravity CLI executable not found: {cmd[0]}") from exc
        raise RuntimeError(f"Failed to launch Antigravity CLI ({cmd[0]}): {exc}") from exc

    line_queue: 'queue.Queue[Tuple[str, Optional[str]]]' = queue.Queue()

    def _read_pipe(pipe, tag: str) -> None:
        try:
            if pipe is not None:
                for line in pipe:
                    line_queue.put((tag, line))
        except Exception:
            pass
        finally:
            line_queue.put((f"{tag}_eof", None))

    stdout_thread = threading.Thread(target=_read_pipe, args=(proc.stdout, 'stdout'), daemon=True)
    stderr_thread = threading.Thread(target=_read_pipe, args=(proc.stderr, 'stderr'), daemon=True)
    stdout_thread.start()
    stderr_thread.start()

    # Send user prompt payload as single NDJSON line over stdin and close stdin (EOF)
    try:
        ndjson_payload = json.dumps(
            {"event": "user", "message": {"role": "user", "content": prompt_input}},
            ensure_ascii=False,
        ) + "\n"
        if proc.stdin is not None:
            proc.stdin.write(ndjson_payload)
            proc.stdin.flush()
            proc.stdin.close()
    except Exception as exc:
        _terminate_process_cleanly(proc)
        raise RuntimeError(f"Failed writing prompt to Antigravity CLI stdin: {exc}") from exc

    deadline = time.monotonic() + timeout
    stdout_eof = False
    stderr_eof = False
    stderr_lines: List[str] = []
    raw_nonjson_stdout: List[str] = []
    emitted_chunks: List[str] = []
    result_response = ""
    result_error = ""

    try:
        while not (stdout_eof and stderr_eof):
            if cancel_event is not None and cancel_event.is_set():
                _terminate_process_cleanly(proc)
                raise RuntimeError("Antigravity CLI generation cancelled.")
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                _terminate_process_cleanly(proc)
                raise RuntimeError("Antigravity CLI timed out while generating a response.")
            try:
                tag, line = line_queue.get(timeout=min(0.15, remaining))
            except queue.Empty:
                continue

            if tag == 'stdout_eof':
                stdout_eof = True
                continue
            if tag == 'stderr_eof':
                stderr_eof = True
                continue
            if tag == 'stderr' and line is not None:
                stderr_lines.append(line)
                continue
            if tag == 'stdout' and line is not None:
                stripped = line.strip()
                if not stripped:
                    continue
                try:
                    ev = json.loads(stripped)
                except Exception:
                    raw_nonjson_stdout.append(stripped)
                    continue
                if not isinstance(ev, dict):
                    continue
                ev_type = ev.get('event')
                if ev_type == 'step_update':
                    su = ev.get('step_update')
                    if isinstance(su, dict) and su.get('step_type') == 'agent_response':
                        delta = su.get('text_delta')
                        if delta:
                            delta_str = str(delta)
                            emitted_chunks.append(delta_str)
                            yield ('chunk', delta_str)
                elif ev_type == 'result':
                    res = ev.get('result')
                    if isinstance(res, dict):
                        resp_val = res.get('response', res.get('text', res.get('output', '')))
                        if resp_val:
                            result_response = str(resp_val)
                        err_val = res.get('error') or res.get('message')
                        if err_val and str(res.get('status', '')).upper() not in ('', 'SUCCESS', 'OK'):
                            result_error = str(err_val)
                elif ev_type == 'error':
                    err_val = ev.get('error') or ev.get('message')
                    if err_val:
                        result_error = str(err_val)

        remaining = max(0.5, deadline - time.monotonic())
        try:
            returncode = proc.wait(timeout=min(5.0, remaining))
        except subprocess.TimeoutExpired:
            _terminate_process_cleanly(proc)
            returncode = proc.returncode if proc.returncode is not None else -1

        if not emitted_chunks and result_response:
            emitted_chunks.append(result_response)
            yield ('chunk', result_response)
        elif not emitted_chunks and returncode == 0 and raw_nonjson_stdout:
            fallback_raw = "\n".join(raw_nonjson_stdout).strip()
            if fallback_raw:
                emitted_chunks.append(fallback_raw)
                yield ('chunk', fallback_raw)

        stderr_text = "".join(stderr_lines).strip()
        stdout_fallback = result_response or "\n".join(raw_nonjson_stdout).strip()
        yield ('done', {
            'returncode': returncode,
            'stderr': stderr_text,
            'stdout_fallback': stdout_fallback,
            'error': result_error,
            'emitted': bool("".join(emitted_chunks).strip()),
        })
    finally:
        stdout_thread.join(timeout=0.3)
        stderr_thread.join(timeout=0.3)


def stream_antigravity_cli(
    system_prompt: str,
    user_message: str,
    model_name: str = "gemini-3.8-flash-low",
    effort: str = "low",
    cli_command: str = "",
    cancel_event: Optional[threading.Event] = None,
) -> Iterator[str]:
    """Stream non-interactive prompt response via agy CLI stdin stream-json transport."""
    executable = str(cli_command or find_antigravity_cli_command()).strip()
    if not executable:
        raise RuntimeError(
            "Antigravity CLI (agy) executable was not found. Verify installation or set AGY path in Settings."
        )

    prompt_input = (
        f"{system_prompt.strip()}\n\n{user_message.strip()}".strip()
        if system_prompt and system_prompt.strip()
        else user_message.strip()
    )

    cmd = _build_agy_stream_cmd(
        executable, model_name=model_name, effort=effort, include_effort=True
    )

    def _run_attempt(attempt_cmd: List[str]) -> Tuple[Dict[str, Any], List[str]]:
        local_chunks: List[str] = []
        done_meta: Dict[str, Any] = {'returncode': 0, 'stderr': '', 'stdout_fallback': '', 'error': '', 'emitted': False}
        for kind, payload in _stream_agy_process_once(
            attempt_cmd, prompt_input, timeout=180.0, cancel_event=cancel_event
        ):
            if kind == 'chunk':
                local_chunks.append(payload)
            elif kind == 'done':
                done_meta = payload
        return done_meta, local_chunks

    done_meta: Dict[str, Any] = {'returncode': 0, 'stderr': '', 'stdout_fallback': '', 'error': '', 'emitted': False}
    streamed_any = False
    for kind, payload in _stream_agy_process_once(
        cmd, prompt_input, timeout=180.0, cancel_event=cancel_event
    ):
        if kind == 'chunk':
            streamed_any = True
            yield payload
        elif kind == 'done':
            done_meta = payload

    returncode = int(done_meta.get('returncode', 0))
    detail = done_meta.get('error') or done_meta.get('stderr') or done_meta.get('stdout_fallback') or f"exit code {returncode}"

    # Fallback guard 1: if --effort conflicted or is unsupported, retry without --effort
    if not streamed_any and returncode != 0 and '--effort' in cmd and any(
        phrase in detail.lower()
        for phrase in ('effort is not supported', 'conflicts with --effort', 'invalid model selection')
    ):
        if cancel_event is not None and cancel_event.is_set():
            raise RuntimeError("Antigravity CLI generation cancelled.")
        cmd_no_effort = _build_agy_stream_cmd(
            executable, model_name=model_name, effort=effort, include_effort=False
        )
        done_meta, retry_chunks = _run_attempt(cmd_no_effort)
        for ch in retry_chunks:
            streamed_any = True
            yield ch
        returncode = int(done_meta.get('returncode', 0))
        detail = done_meta.get('error') or done_meta.get('stderr') or done_meta.get('stdout_fallback') or f"exit code {returncode}"

    # Fallback guard 2: if the model slug is unrecognized/stale, discover live models and retry once
    if not streamed_any and returncode != 0 and 'not recognized as a known model' in detail.lower():
        if cancel_event is not None and cancel_event.is_set():
            raise RuntimeError("Antigravity CLI generation cancelled.")
        live_models = list_antigravity_models(executable)
        if live_models:
            fallback_model = live_models[0]
            for m in live_models:
                if 'flash-low' in m or 'flash' in m or 'hydrogen-low' in m:
                    fallback_model = m
                    break
            retry_cmd = _build_agy_stream_cmd(
                executable, model_name=fallback_model, effort=effort, include_effort=False
            )
            done_meta, retry_chunks = _run_attempt(retry_cmd)
            for ch in retry_chunks:
                streamed_any = True
                yield ch
            returncode = int(done_meta.get('returncode', 0))
            detail = done_meta.get('error') or done_meta.get('stderr') or done_meta.get('stdout_fallback') or f"exit code {returncode}"

    if returncode != 0 and not streamed_any:
        raise RuntimeError(f"Antigravity CLI failed: {detail}")

    if not streamed_any:
        raise RuntimeError("Antigravity CLI returned no output.")


def call_antigravity_cli(
    system_prompt: str,
    user_message: str,
    model_name: str = "gemini-3.8-flash-low",
    effort: str = "low",
    cli_command: str = "",
    cancel_event: Optional[threading.Event] = None,
) -> str:
    """Execute non-interactive prompt call via agy CLI stdin stream-json transport."""
    return "".join(
        stream_antigravity_cli(
            system_prompt=system_prompt,
            user_message=user_message,
            model_name=model_name,
            effort=effort,
            cli_command=cli_command,
            cancel_event=cancel_event,
        )
    ).strip()


def list_antigravity_models(cli_command: str = "", raise_on_error: bool = False) -> List[str]:
    """List models available to the agy CLI session via `agy models`."""
    executable = str(cli_command or find_antigravity_cli_command()).strip()
    fallback = list(AISettings.AGY_MODELS)
    if not executable:
        if raise_on_error:
            raise RuntimeError("Antigravity CLI (agy) executable was not found.")
        return fallback

    run_kwargs = {
        'capture_output': True,
        'text': True,
        'encoding': 'utf-8',
        'errors': 'replace',
        'timeout': 30,
    }
    if sys.platform == 'win32':
        run_kwargs['creationflags'] = getattr(subprocess, 'CREATE_NO_WINDOW', 0)

    cmd = _build_safe_popen_args([executable, 'models'])
    try:
        completed = subprocess.run(cmd, shell=False, **run_kwargs)
        if completed.returncode == 0 and completed.stdout:
            parsed = _parse_agy_models_output(completed.stdout)
            if parsed:
                return parsed
        if raise_on_error:
            detail = (completed.stderr or completed.stdout or f"exit code {completed.returncode}").strip()
            raise RuntimeError(f"Failed to query AGY models: {detail}")
    except Exception as exc:
        if raise_on_error:
            raise
    return fallback


def test_antigravity_connection(model_name: str = "gemini-3.8-flash-low", effort: str = "low", cli_command: str = "") -> str:
    """Run lightweight test query ('hi') to verify CLI connection."""
    test_sys = "You are a test assistant. Reply with the single word HI."
    test_msg = "hi"
    res = call_antigravity_cli(test_sys, test_msg, model_name=model_name, effort=effort, cli_command=cli_command)
    return str(res or '').strip()


class AgyClient(LLMClient):
    """LLM client using Google Antigravity CLI (agy) backend."""

    def __init__(self, model: str = "gemini-3.8-flash-low", effort: str = "low", cli_command: str = ""):
        self.model = model or "gemini-3.8-flash-low"
        self.effort = effort or "low"
        self.cli_command = cli_command or find_antigravity_cli_command()

    def _format_cli_messages(self, messages, system_prompt: str = '') -> Tuple[str, str]:
        user_parts = []
        sys_parts = [system_prompt.strip()] if system_prompt and system_prompt.strip() else []
        for msg in messages:
            role = msg.get('role', 'user') if isinstance(msg, dict) else getattr(msg, 'role', 'user')
            content = msg.get('content', '') if isinstance(msg, dict) else getattr(msg, 'content', '')
            if role == 'system':
                if content:
                    sys_parts.append(str(content))
            else:
                user_parts.append(f"{role.capitalize()}: {content}")
        return "\n".join(sys_parts), ("\n".join(user_parts) if user_parts else "")

    def send_message(self, messages, system_prompt='', max_tokens=1000000,
                     temperature=0.7, on_chunk=None, **kwargs) -> str:
        eff_system, user_message = self._format_cli_messages(messages, system_prompt=system_prompt)
        model = kwargs.get('model') or self.model
        effort = kwargs.get('effort') or self.effort

        response = call_antigravity_cli(
            system_prompt=eff_system,
            user_message=user_message,
            model_name=model,
            effort=effort,
            cli_command=self.cli_command,
            cancel_event=kwargs.get('cancel_event'),
        )
        if on_chunk and response:
            on_chunk(response)
        return response

    def send_message_stream(self, messages, system_prompt='', max_tokens=1000000,
                            temperature=0.7, top_p=1.0, top_k=0,
                            images=None, model=None, on_chunk=None,
                            **kwargs):
        eff_system, user_message = self._format_cli_messages(messages, system_prompt=system_prompt)
        eff_model = model or self.model
        effort = kwargs.get('effort') or self.effort
        for chunk in stream_antigravity_cli(
            system_prompt=eff_system,
            user_message=user_message,
            model_name=eff_model,
            effort=effort,
            cli_command=self.cli_command,
            cancel_event=kwargs.get('cancel_event'),
        ):
            if on_chunk:
                on_chunk(chunk)
            yield chunk

    def get_available_models(self) -> List[str]:
        return list_antigravity_models(self.cli_command)

    def test_connection(self) -> tuple:
        try:
            models = list_antigravity_models(self.cli_command, raise_on_error=True)
            if models and self.model not in models:
                # Check if f"{self.model}-{self.effort}" matches a discovered model
                candidate = f"{self.model}-{self.effort}"
                if candidate in models:
                    self.model = candidate
                else:
                    self.model = models[0]
            res = test_antigravity_connection(
                model_name=self.model,
                effort=self.effort,
                cli_command=self.cli_command
            )
            return True, f"AGY CLI connection successful (model: {self.model})! Output: '{res}'"
        except Exception as e:
            return False, f"AGY CLI connection failed: {e}"


# =============================================================================
# CLI Provider Client
# =============================================================================

class CliClient(LLMClient):
    """LLM client that drives a persistent interactive CLI process.

    The CLI command (e.g. 'gh copilot chat', 'claude', 'gemini') is launched
    once as a subprocess and kept alive for the entire app session.  Each user
    message is written to its stdin; stdout is streamed back until a short
    silence indicates the response is complete.  CLI-native commands such as
    /clear, /model, /models, /help are passed through transparently.
    """

    # After first data arrives, wait this long for more before declaring done.
    SILENCE_TIMEOUT = 3.0
    # Wait up to 30 s for the very first byte after sending a message.
    FIRST_TOKEN_TIMEOUT = 30.0
    # Wait up to 10 s for the startup banner / loading spinner to finish.
    STARTUP_DRAIN_TIMEOUT = 10.0
    # Inter-chunk timeout used inside _drain (smaller than SILENCE_TIMEOUT so
    # the startup drain doesn't take forever between banner chunks).
    DRAIN_INTER_CHUNK_TIMEOUT = 1.0
    # Regex to strip ANSI/VT100/DEC/OSC escape sequences
    _ANSI_RE = re.compile(
        r'\x1b(?:'
        r'\[[0-?]*[ -/]*[@-~]'   # CSI sequences:  ESC [ ... <final>
        r'|[()][AB012]'           # Charset designations
        r'|\][^\x07\x1b]*(?:\x07|\x1b\\)'  # OSC sequences (window title etc.)
        r'|[@-Z\\-_]'            # Two-char sequences (ESC + single byte)
        r'|#[0-9]'               # DEC screen alignment
        r')'
    )
    # Also strip bare \r and non-printable control chars
    _CTRL_RE = re.compile(r'[\x00-\x08\x0b-\x1f\x7f]')

    def __init__(self, command: str, cli_mode: str = "auto", timeout: int = 120):
        self.command = (command or "").strip()
        mode = (cli_mode or "auto").strip().lower()
        self.cli_mode = mode if mode in ("auto", "oneshot", "interactive") else "auto"
        try:
            self.timeout = max(5, int(timeout or 120))
        except (TypeError, ValueError):
            self.timeout = 120
        self._lock = threading.Lock()
        self._process: Optional['subprocess.Popen'] = None
        self._out_queue: 'queue.Queue[Optional[str]]' = queue.Queue()
        self._reader_thread: Optional[threading.Thread] = None

    def _is_oneshot_mode(self, tokens: List[str]) -> bool:
        """Return True if this CLI invocation should run in one-shot non-interactive mode."""
        if self.cli_mode == "oneshot":
            return True
        if self.cli_mode == "interactive":
            return False
        return any("{prompt}" in t or "{prompt_stdin}" in t for t in tokens) or (
            bool(tokens) and tokens[-1] == "-"
        )

    @staticmethod
    def _format_oneshot_prompt(messages, system_prompt: str = '') -> str:
        """Combine system prompt, conversation turns, and latest user message cleanly."""
        turns: List[Tuple[str, str]] = []
        sys_parts: List[str] = [system_prompt.strip()] if system_prompt and system_prompt.strip() else []
        for msg in (messages or []):
            if isinstance(msg, dict):
                role = str(msg.get('role', 'user') or 'user').strip().lower()
                content = str(msg.get('content', '') or '')
            else:
                role = str(getattr(msg, 'role', 'user') or 'user').strip().lower()
                content = str(getattr(msg, 'content', '') or '')
            if not content.strip():
                continue
            if role == 'system':
                sys_parts.append(content.strip())
            else:
                turns.append((role, content.strip()))

        if not sys_parts and len(turns) == 1 and turns[0][0] == 'user':
            return turns[0][1]

        sections: List[str] = []
        if sys_parts:
            sections.append("System:\n" + "\n\n".join(sys_parts))
        if len(turns) == 1:
            sections.append(turns[0][1])
        elif turns:
            history_lines = [f"{role.capitalize()}: {text}" for role, text in turns]
            sections.append("\n\n".join(history_lines))
        return "\n\n".join(sections).strip()

    def _run_oneshot_stream(
        self,
        tokens: List[str],
        messages,
        system_prompt: str = '',
        model=None,
        cancel_event: Optional[threading.Event] = None,
    ):
        """Execute a one-shot CLI subprocess safely, streaming stdout chunks and honoring timeout/cancellation."""
        prompt = self._format_oneshot_prompt(messages, system_prompt=system_prompt)

        argv: List[str] = []
        for tok in tokens:
            if "{model}" in tok:
                if model:
                    argv.append(tok.replace("{model}", str(model)))
                else:
                    if argv and argv[-1] in ("--model", "-m"):
                        argv.pop()
                continue
            argv.append(tok)

        stdin_data: Optional[bytes] = None
        if any("{prompt}" in t for t in argv):
            argv = [
                (prompt if t == "{prompt}" else t.replace("{prompt}", prompt))
                for t in argv
            ]
            stdin_data = None
        elif any("{prompt_stdin}" in t for t in argv):
            cleaned_argv: List[str] = []
            for t in argv:
                if t == "{prompt_stdin}":
                    continue
                stripped_t = t.replace("{prompt_stdin}", "")
                if stripped_t:
                    cleaned_argv.append(stripped_t)
            argv = cleaned_argv
            stdin_data = prompt.encode('utf-8')
        else:
            stdin_data = prompt.encode('utf-8')

        popen_args = _build_safe_popen_args(argv)
        popen_kwargs: Dict[str, Any] = {
            'shell': False,
            'stdin': subprocess.PIPE if stdin_data is not None else subprocess.DEVNULL,
            'stdout': subprocess.PIPE,
            'stderr': subprocess.PIPE,
        }
        if sys.platform == 'win32':
            popen_kwargs['creationflags'] = getattr(subprocess, 'CREATE_NO_WINDOW', 0)

        proc = subprocess.Popen(popen_args, **popen_kwargs)
        chunk_queue: 'queue.Queue[Tuple[str, Optional[bytes]]]' = queue.Queue()

        def _write_stdin() -> None:
            if proc.stdin is None or stdin_data is None:
                return
            try:
                proc.stdin.write(stdin_data)
                proc.stdin.flush()
            except Exception:
                pass
            finally:
                try:
                    proc.stdin.close()
                except Exception:
                    pass

        def _read_stream(stream, tag: str) -> None:
            try:
                if stream is None:
                    return
                read_fn = getattr(stream, 'read1', None) or stream.read
                while True:
                    data = read_fn(4096)
                    if not data:
                        break
                    chunk_queue.put((tag, data))
            except Exception:
                pass
            finally:
                chunk_queue.put((f'{tag}_eof', None))

        threads: List[threading.Thread] = []
        if stdin_data is not None:
            t_in = threading.Thread(target=_write_stdin, daemon=True, name='CliOneshotStdin')
            t_in.start()
            threads.append(t_in)
        t_out = threading.Thread(target=_read_stream, args=(proc.stdout, 'stdout'), daemon=True, name='CliOneshotStdout')
        t_err = threading.Thread(target=_read_stream, args=(proc.stderr, 'stderr'), daemon=True, name='CliOneshotStderr')
        t_out.start()
        t_err.start()
        threads.extend([t_out, t_err])

        decoder = codecs.getincrementaldecoder('utf-8')('replace')
        stderr_chunks: List[bytes] = []
        stdout_eof = False
        stderr_eof = False
        deadline = time.monotonic() + self.timeout

        try:
            while not (stdout_eof and stderr_eof):
                if cancel_event is not None and cancel_event.is_set():
                    if proc.poll() is None:
                        proc.kill()
                    return
                remaining = deadline - time.monotonic()
                if remaining <= 0:
                    if proc.poll() is None:
                        proc.kill()
                    raise RuntimeError(f"CLI command timed out after {self.timeout}s.")
                try:
                    kind, payload = chunk_queue.get(timeout=min(0.15, remaining))
                except queue.Empty:
                    continue
                if kind == 'stdout_eof':
                    stdout_eof = True
                    tail = decoder.decode(b'', final=True)
                    if tail:
                        cleaned_tail = self._strip_ansi(tail)
                        if cleaned_tail:
                            yield cleaned_tail
                elif kind == 'stderr_eof':
                    stderr_eof = True
                elif kind == 'stdout' and payload:
                    text = decoder.decode(payload, final=False)
                    if text:
                        cleaned = self._strip_ansi(text)
                        if cleaned:
                            yield cleaned
                elif kind == 'stderr' and payload:
                    stderr_chunks.append(payload)

            try:
                rc = proc.wait(timeout=5.0)
            except subprocess.TimeoutExpired:
                proc.kill()
                rc = proc.wait(timeout=2.0)

            stderr_text = b''.join(stderr_chunks).decode('utf-8', errors='replace').strip()
            if rc != 0 and stderr_text:
                excerpt = stderr_text[:500]
                raise RuntimeError(f"CLI exited with code {rc}: {excerpt}")
            if rc != 0:
                raise RuntimeError(f"CLI exited with code {rc}.")
        finally:
            if proc.poll() is None:
                try:
                    proc.kill()
                    proc.wait(timeout=1.0)
                except Exception:
                    pass
            self._close_process_handles(proc)
            for th in threads:
                th.join(timeout=0.2)

    # ------------------------------------------------------------------ #
    # LLMClient ABC                                                        #
    # ------------------------------------------------------------------ #

    def send_message(self, messages, system_prompt='', max_tokens=1000000,
                     temperature=0.7, on_chunk=None, **kwargs) -> str:
        full = ''
        for chunk in self.send_message_stream(messages, system_prompt=system_prompt, **kwargs):
            if on_chunk:
                on_chunk(chunk)
            full += chunk
        return full

    def send_message_stream(self, messages, system_prompt='', max_tokens=1000000,
                            temperature=0.7, top_p=1.0, top_k=0,
                            images=None, model=None, on_chunk=None,
                            cancel_event: Optional[threading.Event] = None,
                            **kwargs):
        if cancel_event is not None and cancel_event.is_set():
            return
        tokens = _tokenize_and_validate_cli_command(self.command)
        if self._is_oneshot_mode(tokens):
            yield from self._run_oneshot_stream(
                tokens,
                messages,
                system_prompt=system_prompt,
                model=model,
                cancel_event=cancel_event,
            )
            return

        self._ensure_alive(cancel_event=cancel_event)
        if cancel_event is not None and cancel_event.is_set():
            return

        # Extract last user message content (the CLI session owns its own context)
        last = messages[-1] if messages else {}
        content = last.get('content', '') if isinstance(last, dict) else getattr(last, 'content', '')

        print(f"[DEBUG] CLI send_message_stream: sending '{content[:50]}...'")

        # Write to CLI stdin under lock
        with self._lock:
            proc = self._process
            out_q = self._out_queue
        if proc is None or getattr(proc, 'stdin', None) is None:
            raise RuntimeError("CLI session is not running.")
        proc.stdin.write(content + '\n')
        proc.stdin.flush()

        print(f"[DEBUG] CLI message sent, waiting for response...")

        # Stream response until silence or cancellation; yield each line
        yield from self._iter_response(cancel_event=cancel_event, out_queue=out_q)

    def get_available_models(self) -> List[str]:
        return []  # model managed by the CLI session

    def test_connection(self) -> tuple:
        """Check that the CLI command is safe and reachable without invoking a shell."""
        import subprocess as _sp
        try:
            tokens = _tokenize_and_validate_cli_command(self.command)
        except Exception as exc:
            return False, str(exc)

        resolved_path = tokens[0]
        exe = os.path.basename(resolved_path)
        mode_label = "one-shot mode" if self._is_oneshot_mode(tokens) else "interactive mode"
        _NOT_FOUND = ('not recognized', 'not found', 'no such file',
                      'command not found', 'cannot find', 'is not recognized')
        run_kwargs = {'capture_output': True, 'text': True, 'timeout': 8, 'shell': False}
        if sys.platform == 'win32':
            run_kwargs['creationflags'] = getattr(_sp, 'CREATE_NO_WINDOW', 0)

        for flag in ('--version', '--help'):
            try:
                cmd_args = _build_safe_popen_args([resolved_path, flag])
                r = _sp.run(cmd_args, **run_kwargs)
                output = (r.stdout or r.stderr or '').strip()
                low = output.lower()
                is_not_found = any(p in low for p in _NOT_FOUND)
                if not is_not_found and (r.returncode == 0 or output):
                    first_line = output.split('\n')[0].strip() if output else ''
                    return True, (
                        f'"{resolved_path}" is available ({mode_label}).'
                        + (f'  {first_line}' if first_line else '')
                    )
            except Exception:
                continue
        return False, (
            f'"{exe}" could not be verified from this environment. '
            f'Confirm it runs in your terminal first.'
        )

    # ------------------------------------------------------------------ #
    # Session management                                                   #
    # ------------------------------------------------------------------ #

    @staticmethod
    def _close_process_handles(proc) -> None:
        """Close ConPTY / PTY / pipe handles on *proc* even if already exited."""
        if proc is None:
            return
        if hasattr(proc, 'close'):
            try:
                proc.close()
            except Exception:
                pass
        pty_master = getattr(proc, '_pty_master', None)
        if pty_master is not None:
            try:
                pty_master.close()
            except Exception:
                pass
            proc._pty_master = None
        for attr in ('stdin', 'stdout', 'stderr'):
            stream = getattr(proc, attr, None)
            close_fn = getattr(stream, 'close', None)
            if callable(close_fn):
                try:
                    close_fn()
                except Exception:
                    pass

    def _is_alive(self) -> bool:
        with self._lock:
            proc = self._process
        return proc is not None and proc.poll() is None

    def _ensure_alive(self, cancel_event: Optional[threading.Event] = None):
        out_q = None
        with self._lock:
            proc = self._process
            if proc is None or proc.poll() is not None:
                out_q = self._start_session_locked()
        if out_q is not None:
            self._drain(self.STARTUP_DRAIN_TIMEOUT, cancel_event=cancel_event, out_queue=out_q)

    def _start_session_locked(self) -> 'queue.Queue[Optional[str]]':
        """Start a fresh CLI subprocess; caller must hold ``self._lock``."""
        old_proc = self._process
        self._process = None
        if old_proc is not None:
            try:
                if old_proc.poll() is None:
                    old_proc.terminate()
                    try:
                        old_proc.wait(timeout=1.0)
                    except Exception:
                        pass
            except Exception:
                pass
            self._close_process_handles(old_proc)

        # Fresh queue for new session
        out_q: 'queue.Queue[Optional[str]]' = queue.Queue()
        self._out_queue = out_q
        tokens = _tokenize_and_validate_cli_command(self.command)
        popen_args = _build_safe_popen_args(tokens)
        if sys.platform == 'win32':
            # Use ConPTY so the child process sees isatty(stdout) == True,
            # which keeps interactive TUI tools (e.g. 'gh copilot chat')
            # line-buffered and streaming rather than fully-buffered/silent.
            try:
                self._process = _WinPTY(self.command)
                print('[DEBUG] CLI session started via ConPTY')
            except OSError as _e:
                print(f'[DEBUG] ConPTY unavailable ({_e}), falling back to Popen')
                import subprocess as _sp
                self._process = _sp.Popen(
                    popen_args, shell=False,
                    stdin=_sp.PIPE, stdout=_sp.PIPE, stderr=_sp.STDOUT,
                    text=True, bufsize=1,
                )
        else:
            # Non-Windows: use a pty master/slave pair for the same effect.
            import subprocess as _sp
            import pty as _pty
            import os as _os
            import io as _io
            master_fd, slave_fd = _pty.openpty()
            try:
                proc = _sp.Popen(
                    popen_args, shell=False,
                    stdin=slave_fd, stdout=slave_fd, stderr=slave_fd,
                    close_fds=True,
                    preexec_fn=_os.setsid,
                )
            except Exception:
                for fd in (master_fd, slave_fd):
                    try:
                        _os.close(fd)
                    except OSError:
                        pass
                raise
            _os.close(slave_fd)
            _master_raw = _io.open(master_fd, 'r+b', buffering=0, closefd=True)

            class _PTYStream:
                def write(self, text):
                    _master_raw.write(text.encode('utf-8'))
                def flush(self): pass
                def read(self, n=1):
                    try:
                        data = _master_raw.read(n)
                        return data.decode('utf-8', errors='replace') if data else ''
                    except OSError:
                        return ''
            _stream = _PTYStream()
            proc.stdin  = _stream
            proc.stdout = _stream
            proc._pty_master = _master_raw
            self._process = proc
            print('[DEBUG] CLI session started via POSIX pty')

        self._reader_thread = threading.Thread(
            target=self._reader_loop, args=(self._process, out_q), daemon=True, name='CliReader'
        )
        self._reader_thread.start()
        return out_q

    def _start_session(self):
        with self._lock:
            out_q = self._start_session_locked()
        # Swallow welcome banner / initial prompt
        self._drain(self.STARTUP_DRAIN_TIMEOUT, out_queue=out_q)

    def close_session(self):
        """Terminate the CLI process cleanly and release handles."""
        with self._lock:
            proc = self._process
            self._process = None
        if proc is None:
            return
        try:
            if proc.poll() is None:
                try:
                    proc.stdin.write('/exit\n')
                    proc.stdin.flush()
                    proc.wait(timeout=3)
                except Exception:
                    pass
                if proc.poll() is None:
                    try:
                        proc.terminate()
                    except Exception:
                        pass
        except Exception:
            pass
        # Always close handles (including already-exited _WinPTY instances)
        self._close_process_handles(proc)

    # ------------------------------------------------------------------ #
    # I/O helpers                                                          #
    # ------------------------------------------------------------------ #

    def _reader_loop(self, proc=None, out_q=None):
        """Background: read raw chunks from the PTY and queue them as-is.

        ANSI sequences are preserved here so that _iter_response can feed
        everything through a VT100 screen buffer and reason about the final
        rendered layout rather than the raw byte stream.
        """
        if proc is None:
            with self._lock:
                proc = self._process
        if out_q is None:
            out_q = self._out_queue
        try:
            while True:
                if proc is None:
                    break
                try:
                    stdout = proc.stdout
                    if stdout is None:
                        break
                    # ConPTY path: read a full chunk without blocking on \n
                    if hasattr(stdout, 'read_chunk'):
                        raw = stdout.read_chunk()
                    else:
                        raw = stdout.read(1)
                    if not raw:
                        break
                    out_q.put(raw)  # raw (ANSI intact)
                except (AttributeError, ValueError, OSError):
                    break
        finally:
            out_q.put(None)  # EOF sentinel

    def _drain(
        self,
        timeout: float,
        cancel_event: Optional[threading.Event] = None,
        out_queue: Optional['queue.Queue[Optional[str]]'] = None,
    ) -> str:
        """Collect all pending output up to *timeout* seconds of silence."""
        out_q = out_queue if out_queue is not None else self._out_queue
        buf: list = []
        t = timeout
        deadline = time.monotonic() + t
        while True:
            if cancel_event is not None and cancel_event.is_set():
                break
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                break
            wait_step = min(0.25, remaining) if cancel_event is not None else remaining
            try:
                ch = out_q.get(timeout=wait_step)
                if ch is None:
                    # EOF sentinel — re-queue so _iter_response() can also see it
                    out_q.put(None)
                    break
                buf.append(ch)
                # Use the short drain inter-chunk timeout (not SILENCE_TIMEOUT)
                # so the welcome banner is consumed quickly.
                t = self.DRAIN_INTER_CHUNK_TIMEOUT
                deadline = time.monotonic() + t
            except queue.Empty:
                continue
        return self._strip_ansi(''.join(buf))

    # ---- VT100 screen buffer ------------------------------------------ #

    class _VT100Screen:
        """Minimal VT100/ANSI screen emulator.

        Interprets cursor-movement and erase sequences to maintain a 2-D
        character buffer.  After feeding all raw PTY output, get_rows()
        returns the final rendered text lines — correctly positioned, with
        no escape codes.
        """

        def __init__(self, cols: int = 220, rows: int = 50):
            self.cols = cols
            self.rows = rows
            self.buf  = [[' '] * cols for _ in range(rows)]
            self.cx   = 0   # cursor column (0-based)
            self.cy   = 0   # cursor row    (0-based)

        def feed(self, text: str) -> None:  # noqa: C901
            i = 0
            n = len(text)
            while i < n:
                c = text[i]
                if c == '\x1b' and i + 1 < n:
                    nc = text[i + 1]
                    if nc == '[':
                        # CSI sequence: ESC [ <params> <cmd>
                        j = i + 2
                        while j < n and (text[j].isdigit() or text[j] in ';?'):
                            j += 1
                        if j < n:
                            self._csi(text[j], text[i + 2:j])
                            i = j + 1
                            continue
                    elif nc == ']':
                        # OSC: skip to BEL or ST
                        j = i + 2
                        while j < n and text[j] != '\x07':
                            if text[j] == '\x1b' and j + 1 < n and text[j+1] == '\\':
                                j += 2
                                break
                            j += 1
                        else:
                            j += 1
                        i = j
                        continue
                    else:
                        i += 2
                        continue
                elif c == '\r':
                    self.cx = 0
                elif c == '\n':
                    self.cy = min(self.cy + 1, self.rows - 1)
                elif c == '\b':
                    self.cx = max(self.cx - 1, 0)
                elif ord(c) >= 32:
                    if 0 <= self.cy < self.rows and 0 <= self.cx < self.cols:
                        self.buf[self.cy][self.cx] = c
                    self.cx += 1
                    if self.cx >= self.cols:
                        self.cx = 0
                        self.cy = min(self.cy + 1, self.rows - 1)
                i += 1

        def _csi(self, cmd: str, params: str) -> None:
            raw = params.replace('?', '')
            nums: list = []
            for p in raw.split(';'):
                try:
                    nums.append(int(p))
                except ValueError:
                    nums.append(0)

            def _n(idx: int, default: int = 1) -> int:
                return nums[idx] if idx < len(nums) and nums[idx] else default

            if cmd in ('H', 'f'):
                row = (_n(0, 1)) - 1
                col = (_n(1, 1)) - 1
                self.cy = max(0, min(row, self.rows - 1))
                self.cx = max(0, min(col, self.cols - 1))
            elif cmd == 'A':
                self.cy = max(0, self.cy - _n(0))
            elif cmd == 'B':
                self.cy = min(self.rows - 1, self.cy + _n(0))
            elif cmd == 'C':
                self.cx = min(self.cols - 1, self.cx + _n(0))
            elif cmd == 'D':
                self.cx = max(0, self.cx - _n(0))
            elif cmd == 'G':
                self.cx = max(0, min(_n(0) - 1, self.cols - 1))
            elif cmd == 'd':
                self.cy = max(0, min(_n(0) - 1, self.rows - 1))
            elif cmd == 'J':
                mode = nums[0] if nums else 0
                if mode in (2, 3):
                    self.buf = [[' '] * self.cols for _ in range(self.rows)]
                    self.cx = self.cy = 0
                elif mode == 0:
                    for col in range(self.cx, self.cols):
                        self.buf[self.cy][col] = ' '
                    for row in range(self.cy + 1, self.rows):
                        self.buf[row] = [' '] * self.cols
                elif mode == 1:
                    for col in range(0, self.cx + 1):
                        self.buf[self.cy][col] = ' '
                    for row in range(0, self.cy):
                        self.buf[row] = [' '] * self.cols
            elif cmd == 'K':
                mode = nums[0] if nums else 0
                if mode == 0:
                    for col in range(self.cx, self.cols):
                        self.buf[self.cy][col] = ' '
                elif mode == 1:
                    for col in range(0, self.cx + 1):
                        self.buf[self.cy][col] = ' '
                elif mode == 2:
                    self.buf[self.cy] = [' '] * self.cols
            elif cmd == 'P':
                m = _n(0)
                row = self.buf[self.cy]
                del row[self.cx:self.cx + m]
                row.extend([' '] * m)
            elif cmd == 'L':
                for _ in range(_n(0)):
                    self.buf.insert(self.cy, [' '] * self.cols)
                    self.buf.pop()
            elif cmd == 'M':
                for _ in range(_n(0)):
                    self.buf.pop(self.cy)
                    self.buf.append([' '] * self.cols)
            # Ignore: SGR colour (m), cursor visibility (l/h), margins (r), etc.

        def get_rows(self) -> list:
            """Return trailing-space-stripped row strings."""
            return [''.join(row).rstrip() for row in self.buf]

    # ---- Chrome detection on rendered rows ----------------------------- #

    _BOX_RE      = re.compile(r'^[\u2500-\u257f\u2550-\u256c \u00b7\u200b\u2502]*$')
    _HINT_RE     = re.compile(r'shift\+tab|ctrl\+[a-z]|switch mode|run command|'
                              r'tab to select|enter to confirm|remaining req',
                              re.IGNORECASE)
    _PROMPT_RE   = re.compile(r'^\u276f')          # ❯  input echo
    _GITPATH_RE  = re.compile(r'\u2387|\[\u2387')  # ⎇  git branch
    _WINPATH_RE  = re.compile(r'^[A-Z]:\\')
    _MODEL_RE    = re.compile(r'claude-|gpt-|gemini-|copilot', re.IGNORECASE)

    @classmethod
    def _is_chrome_row(cls, row: str) -> bool:
        """Return True if *row* is TUI chrome rather than AI response text."""
        s = row.strip()
        if not s:
            return True
        if cls._BOX_RE.match(s):
            return True
        if cls._HINT_RE.search(s):
            return True
        if cls._PROMPT_RE.match(s):
            return True
        if cls._GITPATH_RE.search(s):
            return True
        if cls._WINPATH_RE.match(s):
            return True
        if cls._MODEL_RE.search(s) and len(s) < 80:
            return True
        return False

    def _iter_response(
        self,
        cancel_event: Optional[threading.Event] = None,
        out_queue: Optional['queue.Queue[Optional[str]]'] = None,
    ):
        """Collect raw PTY output, render incrementally through VT100 screen.

        Timeout strategy:
        - FIRST_TOKEN_TIMEOUT (30 s) is used as long as the rendered screen
          contains only chrome — i.e. keyboard hints, dividers, input echo.
          This keeps us waiting even when the TUI re-renders its chrome frames
          between sending the message and the AI starting to reply.
        - SILENCE_TIMEOUT (3 s) kicks in the moment we detect actual AI content
          rows on the rendered screen.  Once content has appeared, a 3 s gap
          means the response is complete.
        """
        out_q = out_queue if out_queue is not None else self._out_queue
        screen = self._VT100Screen(cols=220, rows=50)
        got_content = False
        t = self.FIRST_TOKEN_TIMEOUT
        raw_chunks: list = []
        deadline = time.monotonic() + t

        while True:
            if cancel_event is not None and cancel_event.is_set():
                print('[DEBUG] CLI generation cancelled via cancel_event')
                return
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                print(f'[DEBUG] Silence after {len(raw_chunks)} raw chunks '
                      f'(got_content={got_content})')
                break
            wait_step = min(0.25, remaining) if cancel_event is not None else remaining
            try:
                chunk = out_q.get(timeout=wait_step)
                if chunk is None:
                    print(f'[DEBUG] CLI process exited after {len(raw_chunks)} raw chunks')
                    break
                raw_chunks.append(chunk)
                screen.feed(chunk)

                if not got_content:
                    # Check rendered screen for any non-chrome content
                    rows = screen.get_rows()
                    if any(r.strip() and not self._is_chrome_row(r) for r in rows):
                        got_content = True
                        t = self.SILENCE_TIMEOUT
                        print('[DEBUG] Content detected on screen, switching to short timeout')
                    # else: keep FIRST_TOKEN_TIMEOUT — AI hasn't started responding yet
                deadline = time.monotonic() + t
            except queue.Empty:
                continue

        if (cancel_event is not None and cancel_event.is_set()) or not raw_chunks:
            if not raw_chunks:
                print('[DEBUG] No data from CLI provider')
            return

        # Final render and chrome extraction
        rows = screen.get_rows()

        # Debug: show non-empty rendered rows
        print('[DEBUG] Rendered screen rows (non-empty):')
        for i, r in enumerate(rows):
            if r.strip():
                print(f'  [{i:02d}] {repr(r[:120])}')

        content_lines = [r.strip() for r in rows if not self._is_chrome_row(r)]
        response = '\n'.join(content_lines).strip()

        if response:
            print(f'[DEBUG] Extracted response: {repr(response[:300])}')
            yield response
        else:
            print('[DEBUG] All rows were chrome — yielding stripped fallback')
            fallback = self._strip_ansi(''.join(raw_chunks)).strip()
            if fallback:
                yield fallback

    @classmethod
    def _strip_ansi(cls, text: str) -> str:
        cleaned = cls._ANSI_RE.sub('', text).replace('\r', '')
        return cls._CTRL_RE.sub('', cleaned)


# =============================================================================
# LLM Client Factory
# =============================================================================

class _AssistantClient(LLMClient):
    def send_message(self, messages, system_prompt="", max_tokens=4096, temperature=0.7, on_chunk=None):
        history = [{"role": m.role, "content": m.content} for m in messages]
        chunks = []
        for chunk in self.send_message_stream(history, system_prompt=system_prompt, max_tokens=max_tokens,
                                              images=messages[-1].images if messages else None):
            chunks.append(chunk)
            if on_chunk:
                on_chunk(chunk)
        return "".join(chunks)


class ResponsesClient(_AssistantClient):
    """Stream suggestions into the existing review UI, without server-side conversation state."""

    def __init__(self, api_key=""):
        self.api_key = api_key or os.getenv("OPENAI_API_KEY")

    def _client(self):
        if not OPENAI_AVAILABLE:
            raise RuntimeError("Install openai>=1.68 to use the OpenAI provider.")
        if not self.api_key:
            raise ValueError("Configure an OpenAI API key in AI Settings.")
        return import_module("openai").OpenAI(api_key=self.api_key, timeout=60, max_retries=1)

    def get_available_models(self):
        with self._client() as client:
            return sorted(m.id for m in client.models.list() if m.id.startswith(("gpt-", "o3", "o4")))

    def test_connection(self):
        try:
            with self._client() as client:
                client.models.list()
            return True, "OpenAI API connected."
        except Exception:
            return False, "Check the OpenAI SDK, API key and network connection."

    def send_message_stream(self, messages, system_prompt="", model=None, max_tokens=4096,
                            images=None, cancel_event=None, **kwargs):
        if cancel_event and cancel_event.is_set():
            return
        history = [dict(m) for m in messages]
        if images:
            parts = [{"type": "input_text", "text": history[-1]["content"]}]
            parts.extend({"type": "input_image", "image_url": "data:image/jpeg;base64," + image}
                         for image in images)
            history[-1]["content"] = parts
        with self._client() as client:
            try:
                stream = client.responses.create(
                    model=model or AISettings.OPENAI_MODELS[0], instructions=system_prompt,
                    input=history, store=False, stream=True,
                    max_output_tokens=min(16384, max(16, int(max_tokens))),
                )
                with stream:
                    for event in stream:
                        if cancel_event and cancel_event.is_set():
                            return
                        if event.type in ("response.output_text.delta", "response.refusal.delta"):
                            yield event.delta
                        elif event.type in ("error", "response.failed", "response.incomplete"):
                            raise RuntimeError("OpenAI did not complete this response. Check the output limit or retry.")
            except Exception as exc:
                if isinstance(exc, RuntimeError):
                    raise
                status = getattr(exc, "status_code", None)
                raise RuntimeError(f"OpenAI request failed ({status or 'connection'}). Check model access and settings.") from None


class CodexClient(_AssistantClient):
    """Run each request in a fresh directory. Only the final response enters the chat."""

    def __init__(self, cli_path: str = ""):
        self.cli_path = (cli_path or "").strip()

    def get_available_models(self):
        return AISettings.CODEX_MODELS.copy()

    def test_connection(self):
        cmd = find_codex_cli_command(self.cli_path)
        if not cmd:
            return False, "Install the Codex CLI, add it to PATH, or set its path in AI Settings."
        try:
            result = subprocess.run(
                _build_safe_popen_args([cmd, "login", "status"]),
                capture_output=True,
                shell=False,
                timeout=8,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            if result.returncode == 0:
                return True, f"Codex CLI signed in ({cmd})."
        except (OSError, subprocess.TimeoutExpired):
            pass
        return False, "Check your Codex installation and run codex login."

    def send_message_stream(self, messages, system_prompt="", model=None, images=None, cancel_event=None, **kwargs):
        cmd = find_codex_cli_command(self.cli_path)
        if not cmd:
            raise RuntimeError("Install the Codex CLI and sign in with codex login.")
        if cancel_event and cancel_event.is_set():
            return
        prompt = ("You are the writing and spreadsheet assistant. Reply only with suggestions. "
                  "Use only the supplied conversation. Do not run tools or access files.\n"
                  + system_prompt + "\nConversation in JSON:\n" + json.dumps(messages, ensure_ascii=False))
        with tempfile.TemporaryDirectory(prefix="note-codex-") as folder:
            args = [cmd, "exec", "--ephemeral", "--ignore-user-config", "--skip-git-repo-check",
                    "--sandbox", "read-only", "--color", "never"]
            if model and model != "CLI default":
                args.extend(["--model", model])
            for i, image in enumerate(images or []):
                path = Path(folder) / f"image-{i}.jpg"
                path.write_bytes(base64.b64decode(image, validate=True))
                args.extend(["--image", str(path)])
            with subprocess.Popen(
                _build_safe_popen_args([*args, "-"]),
                cwd=folder,
                shell=False,
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
                stderr=subprocess.DEVNULL,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            ) as process:
                data = prompt.encode("utf-8")
                deadline = time.monotonic() + 300
                try:
                    while True:
                        if cancel_event and cancel_event.is_set():
                            return
                        if time.monotonic() > deadline:
                            raise RuntimeError("Codex timed out after five minutes.")
                        try:
                            output, _ = process.communicate(data, timeout=0.2)
                            break
                        except subprocess.TimeoutExpired:
                            data = None
                finally:
                    if process.poll() is None:
                        _terminate_process_cleanly(process)
                        try:
                            process.communicate(timeout=2)
                        except Exception:
                            pass
                if process.returncode or not output.strip():
                    raise RuntimeError("Codex returned no answer. Check CLI version, login status and model access.")
                yield output.decode("utf-8", errors="replace").strip()


def get_llm_client(settings: AISettings) -> Optional[LLMClient]:
    """Factory function to get appropriate LLM client based on settings"""
    provider = settings.provider

    if provider == "openai":
        return ResponsesClient(settings.get_current_api_key())
    if provider == "codex":
        return CodexClient(cli_path=settings.codex_cli_path)
    if provider in ('agy', 'antigravity'):
        cli_cmd = settings.agy_path or find_antigravity_cli_command()
        model = settings.agy_model or AISettings.AGY_MODELS[0]
        effort = settings.agy_effort or 'low'
        return AgyClient(model=model, effort=effort, cli_command=cli_cmd)

    elif provider == 'anthropic':
        if not ANTHROPIC_AVAILABLE:
            return None
        return AnthropicClient(settings.get_current_api_key())
    
    elif provider == 'gemini':
        if not GEMINI_AVAILABLE:
            return None
        return GeminiClient(settings.get_current_api_key())
    
    elif provider == 'ollama':
        if not OLLAMA_AVAILABLE:
            return None
        return OllamaClient(settings.ollama_url)
    
    elif provider == 'deepseek':
        if not OPENAI_AVAILABLE:
            return None
        return DeepSeekClient(settings.get_current_api_key())

    elif provider == 'cli':
        if not settings.cli_command:
            return None
        return CliClient(settings.cli_command, cli_mode=settings.cli_mode, timeout=settings.cli_timeout)

    return None


CLI_PROVIDER_PRESETS: List[Dict[str, Any]] = [
    {"name": "Claude Code (One-shot)", "command": "claude -p {prompt_stdin}", "mode": "oneshot", "bins": ["claude"]},
    {"name": "Gemini CLI (One-shot)", "command": "gemini -p {prompt_stdin}", "mode": "oneshot", "bins": ["gemini"]},
    {"name": "OpenAI Codex CLI (One-shot)", "command": "codex exec --sandbox read-only -", "mode": "oneshot", "bins": ["codex"]},
    {"name": "Aider (One-shot)", "command": "aider --message {prompt} --no-git", "mode": "oneshot", "bins": ["aider"]},
    {"name": "LLM CLI (One-shot)", "command": "llm {prompt}", "mode": "oneshot", "bins": ["llm"]},
    {"name": "GitHub Copilot Chat (Interactive)", "command": "gh copilot chat", "mode": "interactive", "bins": ["gh"]},
]


def discover_ai_providers(
    settings: Optional[AISettings] = None,
    probe_network: bool = False,
) -> Dict[str, Dict[str, Any]]:
    """Inspect availability of built-in AI providers and common external CLI tools."""
    s = settings

    agy_setting = (s.agy_path if s else "").strip()
    agy_names = (
        ['agy.cmd', 'antigravity.cmd', 'agy.exe', 'antigravity.exe', 'agy', 'antigravity']
        if sys.platform == 'win32'
        else ['agy', 'antigravity']
    )
    agy_path = (
        find_cli_executable(
            agy_names,
            env_vars=('ANTIGRAVITY_CLI_PATH', 'AGY_PATH'),
            extra_paths=[agy_setting],
            exclude_basenames=('gemini', 'gemini.exe', 'gemini.cmd', 'gemini.bat'),
        )
        if agy_setting
        else find_antigravity_cli_command()
    )
    agy_source = "setting" if (agy_setting and agy_path) else ("cli" if agy_path else "none")

    codex_setting = (s.codex_cli_path if s else "").strip()
    codex_path = find_codex_cli_command(codex_setting)
    codex_source = "setting" if (codex_setting and codex_path) else ("cli" if codex_path else "none")

    ollama_url = s.ollama_url if s else _normalize_ollama_url()
    env_ollama = bool(os.getenv("OLLAMA_HOST", "").strip())
    if probe_network:
        ol_ok, ol_models, ol_detail = probe_ollama_server(ollama_url)
        ollama_entry: Dict[str, Any] = {
            "available": ol_ok,
            "path": ollama_url,
            "source": "env" if env_ollama else "network",
            "detail": ol_detail,
            "models": ol_models,
        }
    else:
        ollama_entry = {
            "available": bool(ollama_url),
            "path": ollama_url,
            "source": "env" if env_ollama else "setting",
            "detail": f"Configured at {ollama_url}",
        }

    def _api_entry(cfg_key: str, *env_names: str) -> Dict[str, Any]:
        cfg_val = (s.get(cfg_key, "") if s else "").strip()
        if cfg_val:
            return {
                "available": True,
                "path": "",
                "source": "setting",
                "detail": "API key configured in settings.",
            }
        for ev in env_names:
            if os.getenv(ev, "").strip():
                return {
                    "available": True,
                    "path": "",
                    "source": "env",
                    "detail": f"Detected {ev} in environment.",
                }
        return {
            "available": False,
            "path": "",
            "source": "none",
            "detail": f"Not configured (set key or {' / '.join(env_names)}).",
        }

    cli_tools: Dict[str, Dict[str, Any]] = {}
    for tool in ("claude", "gemini", "codex", "gh", "aider", "llm", "agy", "ollama"):
        if tool == "agy":
            t_path = agy_path
        elif tool == "codex":
            t_path = codex_path
        else:
            t_names = [f"{tool}.cmd", f"{tool}.exe", f"{tool}.bat", tool] if sys.platform == 'win32' else [tool]
            t_path = find_cli_executable(t_names)
        cli_tools[tool] = {
            "available": bool(t_path),
            "path": t_path,
            "source": "cli" if t_path else "none",
            "detail": f"Found at {t_path}" if t_path else f"{tool} not found.",
        }

    return {
        "agy": {
            "available": bool(agy_path),
            "path": agy_path,
            "source": agy_source,
            "detail": f"Found at {agy_path}" if agy_path else "Antigravity CLI (agy) not found.",
        },
        "codex": {
            "available": bool(codex_path),
            "path": codex_path,
            "source": codex_source,
            "detail": f"Found at {codex_path}" if codex_path else "Codex CLI not found.",
        },
        "ollama": ollama_entry,
        "anthropic": _api_entry("api_key", "ANTHROPIC_API_KEY"),
        "gemini": _api_entry("gemini_api_key", "GEMINI_API_KEY", "GOOGLE_API_KEY"),
        "openai": _api_entry("openai_api_key", "OPENAI_API_KEY"),
        "deepseek": _api_entry("deepseek_api_key", "DEEPSEEK_API_KEY"),
        "cli_tools": cli_tools,
    }


# =============================================================================
# AI Settings Dialog
# =============================================================================

class AISettingsDialog(_TK_TOPLEVEL_BASE):
    """Dialog for configuring AI providers, generation parameters, instruction harnesses, and actions."""

    PROVIDER_DESCRIPTIONS = {
        'agy': 'Google Antigravity CLI — Local Bridge',
        'anthropic': 'Anthropic Claude — Cloud API',
        'gemini': 'Google Gemini — Generative AI API',
        'deepseek': 'DeepSeek — Chat & Reasoner API',
        'ollama': 'Ollama — Local Open-Weight Models',
        'cli': 'Interactive CLI — Custom Terminal Session',
    }

    def __init__(
        self,
        parent,
        settings: AISettings = None,
        on_save: Optional[Callable] = None,
        initial_tab: int = 0,
    ):
        super().__init__(parent)
        self.parent = parent
        self.settings = settings if settings else get_ai_settings()
        self.on_save = on_save
        self.initial_tab = initial_tab
        self.result = None

        # Staged working copy of reusable instruction harnesses
        self._harnesses: List[Dict[str, str]] = [dict(h) for h in self.settings.prompt_harnesses]
        self._active_harness: str = self.settings.active_harness

        self.title("AI Assistant Configuration")
        self.geometry("660x700")
        self.resizable(True, True)
        self.minsize(620, 620)
        self.transient(parent)
        self.grab_set()
        self.bind("<Escape>", lambda e: self.destroy())

        self._setup_ui()
        self._load_current_settings()

        # Center safely on parent
        self.update_idletasks()
        try:
            x = max(10, parent.winfo_rootx() + (parent.winfo_width() - self.winfo_width()) // 2)
            y = max(10, parent.winfo_rooty() + (parent.winfo_height() - self.winfo_height()) // 2)
            self.geometry(f"+{x}+{y}")
        except Exception:
            pass

    def _create_tooltip(self, widget, text):
        """Attach boundary-clamped tooltip to a configuration control."""
        return ToolTip(widget, text)

    def _setup_ui(self):
        """Setup the redesigned three-tab configuration interface."""
        # Top Royal Purple Header Banner
        banner = tk.Frame(self, bg="#3b1d6e", padx=14, pady=10)
        banner.pack(fill=tk.X, side=tk.TOP)

        title_col = tk.Frame(banner, bg="#3b1d6e")
        title_col.pack(side=tk.LEFT, fill=tk.X, expand=True)
        tk.Label(
            title_col, text="⚙ AI Assistant Configuration",
            font=("Segoe UI", 12, "bold"), fg="#f5f3ff", bg="#3b1d6e", anchor="w"
        ).pack(fill=tk.X)
        tk.Label(
            title_col,
            text="Configure providers, models, generation parameters, and reusable instruction harnesses",
            font=("Segoe UI", 8), fg="#ddd6fe", bg="#3b1d6e", anchor="w"
        ).pack(fill=tk.X)

        self.header_status_badge = tk.Label(
            banner, text="● Ready", font=("Segoe UI", 8, "bold"),
            bg="#4c1d95", fg="#bbf7d0", padx=9, pady=4
        )
        self.header_status_badge.pack(side=tk.RIGHT, padx=(8, 0))

        main_frame = ttk.Frame(self, padding=12)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Notebook with 3 well-structured tabs
        self.nb = ttk.Notebook(main_frame)
        self.nb.pack(fill=tk.BOTH, expand=True, pady=(0, 8))

        # ── Tab 1: Provider & Model ───────────────────────────────────── #
        t_conn = ttk.Frame(self.nb, padding=10)
        self.nb.add(t_conn, text="  🔌 Provider & Model  ")

        prov_frame = ttk.LabelFrame(t_conn, text="AI Provider", padding=10)
        prov_frame.pack(fill=tk.X, pady=(0, 8))
        prov_frame.columnconfigure(1, weight=0)
        prov_frame.columnconfigure(2, weight=1)

        ttk.Label(prov_frame, text="Active Provider:", width=15, anchor=tk.W).grid(row=0, column=0, sticky=tk.W, pady=2)
        self.provider_var = tk.StringVar(value="agy")
        provider_combo = ttk.Combobox(
            prov_frame, textvariable=self.provider_var,
            values=["agy", "anthropic", "gemini", "deepseek", "ollama", "cli"],
            state="readonly", width=22
        )
        provider_combo.grid(row=0, column=1, sticky=tk.W, padx=(6, 10))
        provider_combo.bind("<<ComboboxSelected>>", self._on_provider_change)

        self.provider_desc_label = ttk.Label(
            prov_frame, text=self.PROVIDER_DESCRIPTIONS['agy'],
            font=("Segoe UI", 8, "italic"), foreground="#5b21b6"
        )
        self.provider_desc_label.grid(row=0, column=2, sticky=tk.W)

        # Dynamic credential panel — spacious 2-row layout per provider
        cred_outer = ttk.LabelFrame(t_conn, text="Credentials & Connection", padding=10)
        cred_outer.pack(fill=tk.X, pady=(0, 8))
        self._cred_frames = {}

        # AGY (Google Antigravity CLI)
        f_agy = ttk.Frame(cred_outer)
        f_agy.columnconfigure(1, weight=1)
        ttk.Label(f_agy, text="Executable Path:", width=15, anchor=tk.W).grid(row=0, column=0, sticky=tk.W, pady=(2, 6))
        self.agy_path_var = tk.StringVar()
        self.agy_path_var.trace_add("write", lambda *a: self._update_header_badge())
        self.agy_path_entry = ttk.Entry(f_agy, textvariable=self.agy_path_var)
        self.agy_path_entry.grid(row=0, column=1, columnspan=2, sticky=tk.EW, padx=(6, 0), pady=(2, 6))

        agy_row2 = ttk.Frame(f_agy)
        agy_row2.grid(row=1, column=0, columnspan=3, sticky=tk.EW, pady=(2, 0))
        auto_btn = ttk.Button(agy_row2, text="🔍 Auto-Detect", width=13, command=self._auto_detect_agy_path)
        auto_btn.pack(side=tk.LEFT, padx=(0, 4))
        self._create_tooltip(auto_btn, "Locate the installed 'agy' CLI executable automatically on PATH or standard install locations.")

        browse_btn = ttk.Button(agy_row2, text="📂 Browse...", width=11, command=self._browse_agy_path)
        browse_btn.pack(side=tk.LEFT, padx=(0, 4))

        test_agy_btn = ttk.Button(agy_row2, text="⚡ Test Connection", width=16, command=lambda: self._test_connection('agy'))
        test_agy_btn.pack(side=tk.LEFT, padx=(0, 4))

        signin_btn = ttk.Button(agy_row2, text="🔑 Sign-in Console", width=16, command=launch_cli_auth_window)
        signin_btn.pack(side=tk.LEFT)
        self._create_tooltip(signin_btn, "Open external terminal window running 'agy signin' for interactive authentication.")

        self.agy_effort_var = tk.StringVar(value='low')
        effort_combo = ttk.Combobox(agy_row2, textvariable=self.agy_effort_var, values=AISettings.AGY_EFFORTS, state="readonly", width=8)
        effort_combo.pack(side=tk.RIGHT)
        ttk.Label(agy_row2, text="Effort:").pack(side=tk.RIGHT, padx=(8, 4))
        self._cred_frames['agy'] = f_agy

        # Helper to build uniform 2-row API key provider panels
        def _build_key_panel(prov_key: str, var_attr: str, entry_attr: str, show_var_attr: str, toggle_cmd):
            f_p = ttk.Frame(cred_outer)
            f_p.columnconfigure(1, weight=1)
            ttk.Label(f_p, text="API Key:", width=15, anchor=tk.W).grid(row=0, column=0, sticky=tk.W, pady=(2, 6))
            key_var = tk.StringVar()
            key_var.trace_add("write", lambda *a: self._update_header_badge())
            setattr(self, var_attr, key_var)
            key_ent = ttk.Entry(f_p, textvariable=key_var, show="•")
            key_ent.grid(row=0, column=1, sticky=tk.EW, padx=(6, 6), pady=(2, 6))
            setattr(self, entry_attr, key_ent)

            show_var = tk.BooleanVar(value=False)
            setattr(self, show_var_attr, show_var)
            ttk.Checkbutton(f_p, text="👁 Show", variable=show_var, command=toggle_cmd).grid(row=0, column=2, pady=(2, 6))

            r2 = ttk.Frame(f_p)
            r2.grid(row=1, column=0, columnspan=3, sticky=tk.EW)
            ttk.Button(
                r2, text="⚡ Test Connection", width=16,
                command=lambda k=prov_key: self._test_connection(k)
            ).pack(side=tk.LEFT, padx=(0, 8))
            ttk.Label(
                r2, text=f"Keys are stored locally in {AISettings.CONFIG_FILE.name}",
                font=("Segoe UI", 8), foreground="#64748b"
            ).pack(side=tk.LEFT)
            self._cred_frames[prov_key] = f_p

        _build_key_panel('anthropic', 'api_key_var', 'api_key_entry', 'show_key_var', self._toggle_key_visibility)
        _build_key_panel('gemini', 'gemini_key_var', 'gemini_key_entry', 'show_gemini_key_var', self._toggle_gemini_key_visibility)
        _build_key_panel('deepseek', 'deepseek_key_var', 'deepseek_key_entry', 'show_deepseek_key_var', self._toggle_deepseek_key_visibility)

        # Ollama
        f_oll = ttk.Frame(cred_outer)
        f_oll.columnconfigure(1, weight=1)
        ttk.Label(f_oll, text="Server URL:", width=15, anchor=tk.W).grid(row=0, column=0, sticky=tk.W, pady=(2, 6))
        self.ollama_url_var = tk.StringVar(value="http://localhost:11434")
        self.ollama_url_var.trace_add("write", lambda *a: self._update_header_badge())
        self.ollama_url_entry = ttk.Entry(f_oll, textvariable=self.ollama_url_var)
        self.ollama_url_entry.grid(row=0, column=1, sticky=tk.EW, padx=(6, 0), pady=(2, 6))
        r2_oll = ttk.Frame(f_oll)
        r2_oll.grid(row=1, column=0, columnspan=2, sticky=tk.EW)
        ttk.Button(r2_oll, text="⚡ Test Connection", width=16, command=lambda: self._test_connection('ollama')).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Label(r2_oll, text="Default local endpoint: http://localhost:11434", font=("Segoe UI", 8), foreground="#64748b").pack(side=tk.LEFT)
        self._cred_frames['ollama'] = f_oll

        # CLI
        f_cli = ttk.Frame(cred_outer)
        f_cli.columnconfigure(1, weight=1)
        ttk.Label(f_cli, text="CLI Command:", width=15, anchor=tk.W).grid(row=0, column=0, sticky=tk.W, pady=(2, 6))
        self.cli_cmd_var = tk.StringVar()
        self.cli_cmd_var.trace_add("write", lambda *a: self._update_header_badge())
        self.cli_cmd_entry = ttk.Entry(f_cli, textvariable=self.cli_cmd_var)
        self.cli_cmd_entry.grid(row=0, column=1, sticky=tk.EW, padx=(6, 0), pady=(2, 6))
        self._create_tooltip(
            self.cli_cmd_entry,
            "Enter the command that starts an interactive CLI session,\n"
            "e.g.  gh copilot chat  or  claude  or  gemini\n"
            "The session stays alive while the app is open."
        )
        r2_cli = ttk.Frame(f_cli)
        r2_cli.grid(row=1, column=0, columnspan=2, sticky=tk.EW)
        ttk.Button(r2_cli, text="⚡ Test Session", width=16, command=lambda: self._test_connection('cli')).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Label(r2_cli, text="Examples: gh copilot chat, claude, gemini", font=("Segoe UI", 8), foreground="#64748b").pack(side=tk.LEFT)
        self._cred_frames['cli'] = f_cli

        # Active Model & Connection Status Card (unified on Tab 1)
        model_frame = ttk.LabelFrame(t_conn, text="Active Model & Status", padding=10)
        model_frame.pack(fill=tk.X, pady=(0, 6))
        model_frame.columnconfigure(1, weight=1)

        ttk.Label(model_frame, text="Active Model:", width=15, anchor=tk.W).grid(row=0, column=0, sticky=tk.W, pady=4)
        self.model_var = tk.StringVar()
        self.model_var.trace_add("write", lambda *a: self._update_header_badge())
        self.model_combo = ttk.Combobox(model_frame, textvariable=self.model_var, values=AISettings.ANTHROPIC_MODELS, width=38)
        self.model_combo.grid(row=0, column=1, sticky=tk.EW, padx=(6, 6), pady=4)

        refresh_btn = ttk.Button(model_frame, text="🔄 Refresh List", width=14, command=self._refresh_models)
        refresh_btn.grid(row=0, column=2, pady=4)
        self._create_tooltip(
            refresh_btn,
            "Fetch the latest available models from the selected provider and cache them locally."
        )

        self.conn_feedback_var = tk.StringVar(value="ℹ Click Test Connection or Refresh List to verify availability.")
        self.conn_feedback_lbl = ttk.Label(
            model_frame, textvariable=self.conn_feedback_var,
            font=("Segoe UI", 8), foreground="#475569", wraplength=540
        )
        self.conn_feedback_lbl.grid(row=1, column=0, columnspan=3, sticky=tk.W, pady=(4, 0))

        # ── Tab 2: Generation Parameters ──────────────────────────────── #
        t_params = ttk.Frame(self.nb, padding=10)
        self.nb.add(t_params, text="  🎛 Generation Parameters  ")

        preset_bar = ttk.LabelFrame(t_params, text="Quick Parameter Presets", padding=10)
        preset_bar.pack(fill=tk.X, pady=(0, 10))
        ttk.Button(
            preset_bar, text="🎯 Precise / Factual (0.2)",
            command=lambda: self._apply_param_preset(0.2, 0.9)
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            preset_bar, text="⚖️ Balanced Default (0.7)",
            command=lambda: self._apply_param_preset(0.7, 1.0)
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            preset_bar, text="✨ Creative / Brainstorm (1.1)",
            command=lambda: self._apply_param_preset(1.1, 1.0)
        ).pack(side=tk.LEFT)

        params_frame = ttk.LabelFrame(t_params, text="Sampling & Output Bounds", padding=12)
        params_frame.pack(fill=tk.X, pady=(0, 8))
        params_frame.columnconfigure(3, weight=1)

        # Max Tokens
        ttk.Label(params_frame, text="Max Tokens:", width=18, anchor=tk.W).grid(row=0, column=0, sticky=tk.W, pady=6)
        self.max_tokens_var = tk.IntVar(value=1000000)
        ttk.Spinbox(params_frame, from_=256, to=2000000, textvariable=self.max_tokens_var, width=12).grid(row=0, column=1, sticky=tk.W, padx=(6, 6))
        max_t_tip = ttk.Label(params_frame, text="ℹ️", font=('Segoe UI', 10))
        max_t_tip.grid(row=0, column=2, padx=(2, 8))
        ttk.Label(params_frame, text="Output length limit (256 – 2,000,000 tokens)", font=("Segoe UI", 8), foreground="#64748b").grid(row=0, column=3, sticky=tk.W)
        self._create_tooltip(
            max_t_tip,
            "Maximum number of tokens to generate. Higher = longer responses.\n"
            "Common values: 2048 (concise), 8192 (detailed), 1000000 (extended)."
        )

        # Temperature
        ttk.Label(params_frame, text="Temperature:", width=18, anchor=tk.W).grid(row=1, column=0, sticky=tk.W, pady=6)
        temp_inner = ttk.Frame(params_frame)
        temp_inner.grid(row=1, column=1, sticky=tk.W, padx=(6, 6))
        self.temp_var = tk.DoubleVar(value=0.7)
        self.temp_scale = ttk.Scale(
            temp_inner, from_=0.0, to=2.0, variable=self.temp_var,
            orient=tk.HORIZONTAL, length=150, command=self._update_temp_label
        )
        self.temp_scale.pack(side=tk.LEFT)
        self.temp_label = ttk.Label(temp_inner, text="0.70", width=5, font=("Segoe UI", 9, "bold"))
        self.temp_label.pack(side=tk.LEFT, padx=(6, 0))
        temp_tip = ttk.Label(params_frame, text="ℹ️", font=('Segoe UI', 10))
        temp_tip.grid(row=1, column=2, padx=(2, 8))
        ttk.Label(params_frame, text="0.0 = deterministic · 0.7 = balanced · 1.5+ = creative", font=("Segoe UI", 8), foreground="#64748b").grid(row=1, column=3, sticky=tk.W)
        self._create_tooltip(
            temp_tip,
            "Controls randomness. Lower = more focused & deterministic. Higher = more creative."
        )

        # Top-p
        ttk.Label(params_frame, text="Top-p (Nucleus):", width=18, anchor=tk.W).grid(row=2, column=0, sticky=tk.W, pady=6)
        top_p_inner = ttk.Frame(params_frame)
        top_p_inner.grid(row=2, column=1, sticky=tk.W, padx=(6, 6))
        self.top_p_var = tk.DoubleVar(value=1.0)
        self.top_p_scale = ttk.Scale(
            top_p_inner, from_=0.0, to=1.0, variable=self.top_p_var,
            orient=tk.HORIZONTAL, length=150, command=self._update_top_p_label
        )
        self.top_p_scale.pack(side=tk.LEFT)
        self.top_p_label = ttk.Label(top_p_inner, text="1.00", width=5, font=("Segoe UI", 9, "bold"))
        self.top_p_label.pack(side=tk.LEFT, padx=(6, 0))
        top_p_tip = ttk.Label(params_frame, text="ℹ️", font=('Segoe UI', 10))
        top_p_tip.grid(row=2, column=2, padx=(2, 8))
        ttk.Label(params_frame, text="Cumulative probability cutoff (1.0 = full vocabulary)", font=("Segoe UI", 8), foreground="#64748b").grid(row=2, column=3, sticky=tk.W)
        self._create_tooltip(
            top_p_tip,
            "Nucleus sampling: considers tokens whose cumulative probability exceeds this threshold."
        )

        # Top-k
        ttk.Label(params_frame, text="Top-k:", width=18, anchor=tk.W).grid(row=3, column=0, sticky=tk.W, pady=6)
        self.top_k_var = tk.IntVar(value=0)
        ttk.Spinbox(params_frame, from_=0, to=100, textvariable=self.top_k_var, width=12).grid(row=3, column=1, sticky=tk.W, padx=(6, 6))
        top_k_tip = ttk.Label(params_frame, text="ℹ️", font=('Segoe UI', 10))
        top_k_tip.grid(row=3, column=2, padx=(2, 8))
        ttk.Label(params_frame, text="0 = disabled (model default)", font=("Segoe UI", 8), foreground="#64748b").grid(row=3, column=3, sticky=tk.W)
        self._create_tooltip(top_k_tip, "Consider only the top-k most likely candidate tokens. Leave at 0 for defaults.")

        # Image Max Size
        ttk.Label(params_frame, text="Image Max Size:", width=18, anchor=tk.W).grid(row=4, column=0, sticky=tk.W, pady=6)
        img_inner = ttk.Frame(params_frame)
        img_inner.grid(row=4, column=1, sticky=tk.W, padx=(6, 6))
        self.img_size_var = tk.IntVar(value=512)
        ttk.Spinbox(img_inner, from_=256, to=1024, increment=128, textvariable=self.img_size_var, width=12).pack(side=tk.LEFT)
        ttk.Label(img_inner, text="px").pack(side=tk.LEFT, padx=(4, 0))
        img_tip = ttk.Label(params_frame, text="ℹ️", font=('Segoe UI', 10))
        img_tip.grid(row=4, column=2, padx=(2, 8))
        ttk.Label(params_frame, text="Downscale ceiling for attached screenshots & figures", font=("Segoe UI", 8), foreground="#64748b").grid(row=4, column=3, sticky=tk.W)
        self._create_tooltip(img_tip, "Maximum dimension for images sent to multimodal models.")

        # ── Tab 3: Harnesses & Actions ─────────────────────────────────── #
        t_prompt = ttk.Frame(self.nb, padding=10)
        self.nb.add(t_prompt, text="  🧭 Harnesses & Actions  ")

        prompt_frame = ttk.LabelFrame(t_prompt, text="System Instruction Harnesses (Reusable Prompts)", padding=10)
        prompt_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 8))

        harness_bar = ttk.Frame(prompt_frame)
        harness_bar.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(harness_bar, text="Saved Harness:").pack(side=tk.LEFT, padx=(0, 6))
        self.harness_var = tk.StringVar(value=self._active_harness)
        self.harness_combo = ttk.Combobox(
            harness_bar, textvariable=self.harness_var,
            values=[h['name'] for h in self._harnesses], state='readonly', width=22
        )
        self.harness_combo.pack(side=tk.LEFT, padx=(0, 6))
        self.harness_combo.bind('<<ComboboxSelected>>', self._on_harness_selected)

        h_save_btn = ttk.Button(harness_bar, text="💾 Save", width=8, command=self._save_current_harness)
        h_save_btn.pack(side=tk.LEFT, padx=2)
        self._create_tooltip(h_save_btn, "Update the selected harness with the instructions currently shown below.")

        h_new_btn = ttk.Button(harness_bar, text="➕ Save As New...", width=14, command=self._save_harness_as_new)
        h_new_btn.pack(side=tk.LEFT, padx=2)
        self._create_tooltip(h_new_btn, "Save the current instructions as a new named reusable harness.")

        h_ren_btn = ttk.Button(harness_bar, text="✏️ Rename", width=9, command=self._rename_current_harness)
        h_ren_btn.pack(side=tk.LEFT, padx=2)

        h_del_btn = ttk.Button(harness_bar, text="🗑 Delete", width=8, command=self._delete_current_harness)
        h_del_btn.pack(side=tk.LEFT, padx=2)

        text_container = ttk.Frame(prompt_frame)
        text_container.pack(fill=tk.BOTH, expand=True)
        self.system_prompt_text = tk.Text(text_container, height=7, wrap=tk.WORD, font=("Segoe UI", 9), padx=6, pady=4)
        prompt_sb = ttk.Scrollbar(text_container, orient=tk.VERTICAL, command=self.system_prompt_text.yview)
        self.system_prompt_text.configure(yscrollcommand=prompt_sb.set)
        prompt_sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.system_prompt_text.pack(fill=tk.BOTH, expand=True)
        self.system_prompt_text.bind("<KeyRelease>", lambda e: self._update_prompt_char_count())

        prompt_meta = ttk.Frame(prompt_frame)
        prompt_meta.pack(fill=tk.X, pady=(4, 0))
        ttk.Label(
            prompt_meta,
            text="Select a harness from the dropdown or edit below, then click Save to store updates for quick switching in AI Chat.",
            font=("Segoe UI", 8), foreground="#64748b"
        ).pack(side=tk.LEFT)
        self.prompt_char_label = ttk.Label(prompt_meta, text="0 chars", font=("Segoe UI", 8), foreground="#5b21b6")
        self.prompt_char_label.pack(side=tk.RIGHT)

        ctx_frame = ttk.LabelFrame(t_prompt, text="Context Menu AI Actions", padding=10)
        ctx_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 4))

        ctx_top = ttk.Frame(ctx_frame)
        ctx_top.pack(fill=tk.X, pady=(0, 4))
        ttk.Label(
            ctx_top, text="Right-click actions for selected text. Use {selection} as placeholder.",
            font=('Segoe UI', 8), foreground='#64748b'
        ).pack(side=tk.LEFT)
        ttk.Button(ctx_top, text="➕ Add Action", command=self._add_context_action).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(ctx_top, text="↺ Reset Defaults", command=self._reset_context_actions).pack(side=tk.RIGHT)

        self.ctx_list_frame = ttk.Frame(ctx_frame)
        self.ctx_list_frame.pack(fill=tk.BOTH, expand=True)

        self.ctx_canvas = tk.Canvas(self.ctx_list_frame, height=115, bg='#ffffff', highlightthickness=0)
        ctx_scrollbar = ttk.Scrollbar(self.ctx_list_frame, orient=tk.VERTICAL, command=self.ctx_canvas.yview)
        self.ctx_inner = ttk.Frame(self.ctx_canvas)
        self.ctx_inner.bind(
            '<Configure>',
            lambda e: self.ctx_canvas.configure(scrollregion=self.ctx_canvas.bbox('all'))
        )
        self.ctx_canvas.create_window((0, 0), window=self.ctx_inner, anchor='nw')
        self.ctx_canvas.configure(yscrollcommand=ctx_scrollbar.set)
        self.ctx_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ctx_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # Mousewheel support inside Context Menu Actions canvas (local bindings only)
        def _on_ctx_wheel(e):
            if getattr(e, 'delta', 0):
                self.ctx_canvas.yview_scroll(int(-1 * (e.delta / 120)), "units")
            return "break"
        self._on_ctx_wheel = _on_ctx_wheel
        self.ctx_canvas.bind("<MouseWheel>", self._on_ctx_wheel)
        self.ctx_inner.bind("<MouseWheel>", self._on_ctx_wheel)

        self.ctx_action_widgets = []

        # ── Footer Separator & Action Buttons ─────────────────────────── #
        ttk.Separator(main_frame, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(0, 8))
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X)

        ttk.Button(btn_frame, text="↺ Reset Defaults", width=16, command=self._reset_to_defaults).pack(side=tk.LEFT)
        ttk.Button(btn_frame, text="✕ Discard Changes", width=16, command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btn_frame, text="✔ Save Changes", width=16, command=self._save_settings).pack(side=tk.RIGHT)

        if isinstance(self.initial_tab, int) and 0 <= self.initial_tab < self.nb.index("end"):
            self.nb.select(self.initial_tab)

    def _update_header_badge(self):
        if not hasattr(self, "header_status_badge"):
            return
        prov = self.provider_var.get()
        names = {'agy': 'AGY', 'anthropic': 'Claude', 'gemini': 'Gemini', 'deepseek': 'DeepSeek', 'ollama': 'Ollama', 'cli': 'CLI'}
        label = names.get(prov, prov.upper())
        model = self.model_var.get().strip()

        configured = False
        if prov == 'agy':
            configured = bool(self.agy_path_var.get().strip() or find_antigravity_cli_command())
        elif prov == 'anthropic':
            configured = bool(self.api_key_var.get().strip())
        elif prov == 'gemini':
            configured = bool(self.gemini_key_var.get().strip())
        elif prov == 'deepseek':
            configured = bool(self.deepseek_key_var.get().strip())
        elif prov == 'ollama':
            configured = bool(self.ollama_url_var.get().strip())
        elif prov == 'cli':
            configured = bool(self.cli_cmd_var.get().strip())

        if configured:
            short_model = (model[:22] + '…') if len(model) > 23 else model
            badge_txt = f"● {label} · {short_model}" if short_model and short_model != '(managed by CLI)' else f"● {label} · Ready"
            self.header_status_badge.config(text=badge_txt, fg="#bbf7d0", bg="#4c1d95")
        else:
            self.header_status_badge.config(text=f"○ {label} · Setup Required", fg="#fde68a", bg="#581c87")

    def _apply_param_preset(self, temp: float, top_p: float):
        self.temp_var.set(temp)
        self.top_p_var.set(top_p)
        self._update_temp_label()
        self._update_top_p_label()

    def _update_prompt_char_count(self):
        if hasattr(self, "prompt_char_label") and hasattr(self, "system_prompt_text"):
            cnt = len(self.system_prompt_text.get("1.0", "end-1c"))
            self.prompt_char_label.config(text=f"{cnt:,} chars")

    def _refresh_harness_combo(self):
        names = [h['name'] for h in self._harnesses]
        self.harness_combo['values'] = names
        if self._active_harness not in names and names:
            self._active_harness = names[0]
        self.harness_var.set(self._active_harness)

    def _on_harness_selected(self, event=None):
        chosen = self.harness_var.get()
        self._active_harness = chosen
        for h in self._harnesses:
            if h['name'] == chosen:
                self.system_prompt_text.delete("1.0", tk.END)
                self.system_prompt_text.insert("1.0", h['prompt'])
                self._update_prompt_char_count()
                break

    def _save_current_harness(self):
        name = self.harness_var.get().strip() or self._active_harness or 'Default Assistant'
        prompt = self.system_prompt_text.get("1.0", "end-1c").strip()
        for h in self._harnesses:
            if h['name'] == name:
                h['prompt'] = prompt
                break
        else:
            self._harnesses.append({'name': name, 'prompt': prompt})
        self._active_harness = name
        self._refresh_harness_combo()
        messagebox.showinfo("Harness Saved", f"Updated instruction harness '{name}'.", parent=self)

    def _save_harness_as_new(self):
        new_name = simpledialog.askstring("Save Harness As New", "Enter a name for this instruction harness:", parent=self)
        if not new_name:
            return
        new_name = new_name.strip()
        if not new_name:
            return
        prompt = self.system_prompt_text.get("1.0", "end-1c").strip()
        for h in self._harnesses:
            if h['name'] == new_name:
                h['prompt'] = prompt
                break
        else:
            self._harnesses.append({'name': new_name, 'prompt': prompt})
        self._active_harness = new_name
        self._refresh_harness_combo()

    def _rename_current_harness(self):
        old_name = self.harness_var.get().strip()
        if not old_name:
            return
        new_name = simpledialog.askstring("Rename Harness", f"Rename '{old_name}' to:", initialvalue=old_name, parent=self)
        if not new_name:
            return
        new_name = new_name.strip()
        if not new_name or new_name == old_name:
            return
        if any(h['name'] == new_name for h in self._harnesses):
            messagebox.showwarning("Rename Harness", f"A harness named '{new_name}' already exists.", parent=self)
            return
        for h in self._harnesses:
            if h['name'] == old_name:
                h['name'] = new_name
                break
        self._active_harness = new_name
        self._refresh_harness_combo()

    def _delete_current_harness(self):
        target = self.harness_var.get().strip()
        if len(self._harnesses) <= 1:
            messagebox.showwarning("Delete Harness", "At least one instruction harness must remain.", parent=self)
            return
        self._harnesses = [h for h in self._harnesses if h['name'] != target]
        self._active_harness = self._harnesses[0]['name']
        self._refresh_harness_combo()
        self._on_harness_selected()

    def _reset_context_actions(self):
        for w in self.ctx_action_widgets:
            w['frame'].destroy()
        self.ctx_action_widgets.clear()
        for action in AISettings.DEFAULT_SETTINGS['context_menu_actions']:
            self._add_context_action_row(action.get('name', ''), action.get('prompt', ''), action.get('enabled', True))

    def _reset_to_defaults(self):
        if not messagebox.askyesno("Reset Defaults", "Reset generation parameters, harnesses prompt, and context actions to defaults?", parent=self):
            return
        self.max_tokens_var.set(1000000)
        self._apply_param_preset(0.7, 1.0)
        self.top_k_var.set(0)
        self.img_size_var.set(512)
        self._harnesses = [dict(h) for h in AISettings.DEFAULT_HARNESSES]
        self._active_harness = 'Default Assistant'
        self._refresh_harness_combo()
        self._on_harness_selected()
        self._reset_context_actions()

    def _auto_detect_agy_path(self):
        cmd = find_antigravity_cli_command()
        if cmd:
            self.agy_path_var.set(cmd)
            self.conn_feedback_var.set(f"✔ Auto-detected AGY CLI at: {cmd}")
            messagebox.showinfo("Auto-detect", f"Found AGY CLI executable at:\n{cmd}", parent=self)
        else:
            self.conn_feedback_var.set("⚠ Could not auto-detect AGY CLI executable.")
            messagebox.showwarning("Auto-detect", "Could not locate agy executable automatically. Please browse manually.", parent=self)

    def _browse_agy_path(self):
        filename = filedialog.askopenfilename(
            title="Select agy executable",
            filetypes=[("Executables", "*.exe *.cmd *.bat"), ("All Files", "*.*")],
            parent=self
        )
        if filename:
            self.agy_path_var.set(filename)

    def _load_current_settings(self):
        """Load current settings into the dialog"""
        self.provider_var.set(self.settings.provider)
        self.api_key_var.set(self.settings.api_key)
        self.gemini_key_var.set(self.settings.gemini_api_key)
        self.deepseek_key_var.set(self.settings.deepseek_api_key)
        self.ollama_url_var.set(self.settings.ollama_url)
        self.cli_cmd_var.set(self.settings.cli_command)
        self.agy_path_var.set(self.settings.agy_path or find_antigravity_cli_command())
        self.agy_effort_var.set(self.settings.agy_effort or 'low')
        self.model_var.set(self.settings.model)
        self.max_tokens_var.set(self.settings.max_tokens)
        self.temp_var.set(self.settings.temperature)
        self.top_p_var.set(self.settings.top_p)
        self.top_k_var.set(self.settings.top_k)
        self.img_size_var.set(self.settings.image_max_size[0])
        self._refresh_harness_combo()
        self.system_prompt_text.delete("1.0", tk.END)
        self.system_prompt_text.insert("1.0", self.settings.system_prompt)
        self._update_prompt_char_count()
        self._update_temp_label()
        self._update_top_p_label()
        self._on_provider_change()

        if self.settings.api_key:
            self.api_key_entry.config(show="•")
        if self.settings.gemini_api_key:
            self.gemini_key_entry.config(show="•")
        if self.settings.deepseek_api_key:
            self.deepseek_key_entry.config(show="•")

        self._load_context_actions()
        self._update_header_badge()

    def _load_context_actions(self):
        """Populate context menu actions list from settings"""
        for w in self.ctx_action_widgets:
            w['frame'].destroy()
        self.ctx_action_widgets.clear()

        actions = self.settings.context_menu_actions
        for action in actions:
            self._add_context_action_row(
                action.get('name', ''), action.get('prompt', ''), action.get('enabled', True)
            )

    def _add_context_action(self):
        """Add a new empty context menu action row"""
        self._add_context_action_row('New Action', 'Instruction for AI about {selection}', True)

    def _add_context_action_row(self, name: str, prompt: str, enabled: bool):
        """Add a single context action row to the config UI"""
        row_frame = ttk.Frame(self.ctx_inner)
        row_frame.pack(fill=tk.X, pady=2, padx=2)

        enabled_var = tk.BooleanVar(value=enabled)
        ttk.Checkbutton(row_frame, variable=enabled_var).pack(side=tk.LEFT, padx=(0, 3))

        name_var = tk.StringVar(value=name)
        name_entry = ttk.Entry(row_frame, textvariable=name_var, width=15)
        name_entry.pack(side=tk.LEFT, padx=(0, 4))

        prompt_var = tk.StringVar(value=prompt)
        prompt_entry = ttk.Entry(row_frame, textvariable=prompt_var, width=38)
        prompt_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 4))

        if name == 'Transfer to Chat':
            prompt_entry.config(state=tk.DISABLED)

        remove_btn = ttk.Button(
            row_frame, text="🗑", width=3,
            command=lambda: self._remove_context_action(row_frame)
        )
        remove_btn.pack(side=tk.RIGHT)

        if hasattr(self, '_on_ctx_wheel'):
            self._bind_ctx_wheel_recursive(row_frame)

        self.ctx_action_widgets.append({
            'frame': row_frame,
            'enabled_var': enabled_var,
            'name_var': name_var,
            'prompt_var': prompt_var,
        })

    def _bind_ctx_wheel_recursive(self, widget):
        """Bind local <MouseWheel> scrolling on ctx_canvas child widgets."""
        try:
            widget.bind("<MouseWheel>", self._on_ctx_wheel, add=True)
            for child in widget.winfo_children():
                self._bind_ctx_wheel_recursive(child)
        except Exception:
            pass

    def _remove_context_action(self, frame):
        """Remove a context action row"""
        for w in self.ctx_action_widgets:
            if w['frame'] is frame:
                self.ctx_action_widgets.remove(w)
                break
        frame.destroy()

    def _toggle_key_visibility(self):
        """Toggle Anthropic API key visibility"""
        self.api_key_entry.config(show="" if self.show_key_var.get() else "•")

    def _toggle_gemini_key_visibility(self):
        """Toggle Gemini API key visibility"""
        self.gemini_key_entry.config(show="" if self.show_gemini_key_var.get() else "•")

    def _toggle_deepseek_key_visibility(self):
        """Toggle DeepSeek API key visibility"""
        self.deepseek_key_entry.config(show="" if self.show_deepseek_key_var.get() else "•")

    def _update_temp_label(self, *args):
        """Update temperature label"""
        self.temp_label.config(text=f"{self.temp_var.get():.2f}")

    def _update_top_p_label(self, *args):
        """Update top-p label"""
        self.top_p_label.config(text=f"{self.top_p_var.get():.2f}")

    def _on_provider_change(self, event=None):
        """Handle provider change: update credential panel, description, and model list."""
        provider = self.provider_var.get()
        current_model = self.model_var.get()

        if hasattr(self, "provider_desc_label"):
            self.provider_desc_label.config(text=self.PROVIDER_DESCRIPTIONS.get(provider, ''))

        for p, f in self._cred_frames.items():
            if p == provider:
                f.pack(fill=tk.X)
            else:
                f.pack_forget()

        if provider in ('agy', 'antigravity'):
            cached = self.settings.get('cached_agy_models', [])
            models = cached if cached else AISettings.AGY_MODELS
            self.model_combo['values'] = models
            current_agy = self.settings.agy_model
            self.model_var.set(current_agy if current_agy in models else (models[0] if models else AISettings.AGY_MODELS[0]))
        elif provider == 'cli':
            self.model_combo['values'] = []
            self.model_var.set('(managed by CLI)')
            self.model_combo.config(state='disabled')
            self._update_header_badge()
            return

        self.model_combo.config(state='normal')

        if provider == 'anthropic':
            cached = self.settings.get('cached_anthropic_models', [])
            models = cached if cached else AISettings.ANTHROPIC_MODELS
            self.model_combo['values'] = models
            if current_model not in models:
                self.model_var.set(models[0] if models else '')
        elif provider == 'gemini':
            cached = self.settings.get('cached_gemini_models', [])
            models = cached if cached else AISettings.GEMINI_MODELS
            self.model_combo['values'] = models
            if current_model not in models:
                self.model_var.set(models[0] if models else '')
        elif provider == 'deepseek':
            cached = self.settings.get('cached_deepseek_models', [])
            models = cached if cached else AISettings.DEEPSEEK_MODELS
            self.model_combo['values'] = models
            if current_model not in models:
                self.model_var.set(models[0] if models else '')
        elif provider == 'ollama':
            cached = self.settings.get('cached_ollama_models', [])
            models = cached if cached else AISettings.OLLAMA_MODELS
            self.model_combo['values'] = models
            if current_model not in models:
                self.model_var.set(models[0] if models else '')

        self._update_header_badge()

    def _refresh_models(self):
        """Fetch available models from the API and cache them"""
        provider = self.provider_var.get()

        if provider in ('agy', 'antigravity'):
            cli_cmd = self.agy_path_var.get().strip()
            try:
                models = list_antigravity_models(cli_cmd, raise_on_error=True)
                if models:
                    self.model_combo['values'] = models
                    if self.model_var.get().strip() not in models:
                        self.model_var.set(models[0])
                    self.settings.set('cached_agy_models', models)
                    self.settings.save()
                    self.conn_feedback_var.set(f"✔ Loaded {len(models)} AGY models.")
                    messagebox.showinfo("Success", f"Found {len(models)} AGY models (cached).", parent=self)
                else:
                    self.conn_feedback_var.set("⚠ No AGY models returned.")
                    messagebox.showwarning("Warning", "No AGY models found.", parent=self)
            except Exception as e:
                self.conn_feedback_var.set(f"✖ AGY error: {str(e)}")
                messagebox.showerror("Error", f"Failed to fetch AGY models: {str(e)}", parent=self)

        elif provider == 'anthropic':
            api_key = self.api_key_var.get()
            if not api_key:
                messagebox.showwarning("Warning", "Please enter an Anthropic API key first.", parent=self)
                return
            try:
                client = AnthropicClient(api_key)
                models = client.get_available_models()
                if models:
                    self.model_combo['values'] = models
                    self.settings.set('cached_anthropic_models', models)
                    self.settings.save()
                    self.conn_feedback_var.set(f"✔ Loaded {len(models)} Anthropic models.")
                    messagebox.showinfo("Success", f"Found {len(models)} Anthropic models (cached).", parent=self)
                else:
                    messagebox.showwarning("Warning", "No models found.", parent=self)
            except Exception as e:
                self.conn_feedback_var.set(f"✖ Failed to fetch Anthropic models: {e}")
                messagebox.showerror("Error", f"Failed to fetch models: {str(e)}", parent=self)

        elif provider == 'gemini':
            api_key = self.gemini_key_var.get()
            if not api_key:
                messagebox.showwarning("Warning", "Please enter a Gemini API key first.", parent=self)
                return
            try:
                client = GeminiClient(api_key)
                models = client.get_available_models()
                if models:
                    self.model_combo['values'] = models
                    self.settings.set('cached_gemini_models', models)
                    self.settings.save()
                    self.conn_feedback_var.set(f"✔ Loaded {len(models)} Gemini models.")
                    messagebox.showinfo("Success", f"Found {len(models)} Gemini models (cached).", parent=self)
                else:
                    messagebox.showwarning("Warning", "No models found.", parent=self)
            except Exception as e:
                self.conn_feedback_var.set(f"✖ Failed to fetch Gemini models: {e}")
                messagebox.showerror("Error", f"Failed to fetch models: {str(e)}", parent=self)

        elif provider == 'deepseek':
            api_key = self.deepseek_key_var.get()
            if not api_key:
                messagebox.showwarning("Warning", "Please enter a DeepSeek API key first.", parent=self)
                return
            try:
                client = DeepSeekClient(api_key)
                models = client.get_available_models()
                if models:
                    self.model_combo['values'] = models
                    self.settings.set('cached_deepseek_models', models)
                    self.settings.save()
                    self.conn_feedback_var.set(f"✔ Loaded {len(models)} DeepSeek models.")
                    messagebox.showinfo("Success", f"Found {len(models)} DeepSeek models (cached).", parent=self)
                else:
                    messagebox.showwarning("Warning", "No models found.", parent=self)
            except Exception as e:
                self.conn_feedback_var.set(f"✖ Failed to fetch DeepSeek models: {e}")
                messagebox.showerror("Error", f"Failed to fetch models: {str(e)}", parent=self)

        elif provider == 'ollama':
            ollama_url = self.ollama_url_var.get()
            try:
                client = OllamaClient(ollama_url)
                models = client.get_available_models()
                if models:
                    self.model_combo['values'] = models
                    self.settings.set('cached_ollama_models', models)
                    self.settings.save()
                    self.conn_feedback_var.set(f"✔ Loaded {len(models)} Ollama models.")
                    messagebox.showinfo("Success", f"Found {len(models)} Ollama models (cached).", parent=self)
                else:
                    messagebox.showwarning("Warning", "No models found. Run 'ollama pull <model>' to download models.", parent=self)
            except Exception as e:
                self.conn_feedback_var.set(f"✖ Ollama connection error: {e}")
                messagebox.showerror("Error", f"Failed to fetch models: {str(e)}", parent=self)

    def _test_connection(self, provider: str = None):
        """Test API connection for specified provider and cache models on success"""
        if provider is None:
            provider = self.provider_var.get()

        client = None
        if provider in ('agy', 'antigravity'):
            cli_cmd = self.agy_path_var.get().strip()
            effort = self.agy_effort_var.get().strip() or 'low'
            model = self.model_var.get().strip() or AISettings.AGY_MODELS[0]
            try:
                discovered = list_antigravity_models(cli_cmd, raise_on_error=True)
                if discovered:
                    self.model_combo['values'] = discovered
                    self.settings.set('cached_agy_models', discovered)
                    if model not in discovered:
                        candidate = f"{model}-{effort}"
                        model = candidate if candidate in discovered else discovered[0]
                        self.model_var.set(model)
                    self.settings.agy_model = model
                    self.settings.save()
            except Exception as e:
                self.conn_feedback_var.set(f"✖ AGY check failed: {e}")
                messagebox.showerror("Error", f"AGY CLI model check failed: {e}", parent=self)
                return
            client = AgyClient(model=model, effort=effort, cli_command=cli_cmd)
            success, message = client.test_connection()
        elif provider == 'anthropic':
            api_key = self.api_key_var.get()
            if not api_key:
                messagebox.showwarning("Warning", "Please enter an Anthropic API key first.", parent=self)
                return
            client = AnthropicClient(api_key)
            success, message = client.test_connection()
        elif provider == 'gemini':
            api_key = self.gemini_key_var.get()
            if not api_key:
                messagebox.showwarning("Warning", "Please enter a Gemini API key first.", parent=self)
                return
            client = GeminiClient(api_key)
            success, message = client.test_connection()
        elif provider == 'deepseek':
            api_key = self.deepseek_key_var.get()
            if not api_key:
                messagebox.showwarning("Warning", "Please enter a DeepSeek API key first.", parent=self)
                return
            client = DeepSeekClient(api_key)
            success, message = client.test_connection()
        elif provider == 'ollama':
            ollama_url = self.ollama_url_var.get()
            client = OllamaClient(ollama_url)
            success, message = client.test_connection()
        elif provider == 'cli':
            cmd = self.cli_cmd_var.get().strip()
            if not cmd:
                messagebox.showwarning("Warning", "Please enter a CLI command first.", parent=self)
                return
            client = CliClient(cmd)
            success, message = client.test_connection()
            self.conn_feedback_var.set(f"✔ {message}" if success else f"✖ {message}")
            if success:
                messagebox.showinfo("Success", message, parent=self)
            else:
                messagebox.showerror("Error", message, parent=self)
            return
        else:
            messagebox.showwarning("Warning", "Unknown provider.", parent=self)
            return

        if success:
            try:
                models = client.get_available_models()
                if models:
                    self.model_combo['values'] = models
                    if provider in ('agy', 'antigravity'):
                        self.settings.set('cached_agy_models', models)
                    elif provider == 'anthropic':
                        self.settings.set('cached_anthropic_models', models)
                    elif provider == 'gemini':
                        self.settings.set('cached_gemini_models', models)
                    elif provider == 'deepseek':
                        self.settings.set('cached_deepseek_models', models)
                    elif provider == 'ollama':
                        self.settings.set('cached_ollama_models', models)
                    self.settings.save()
                    message += f"\nLoaded {len(models)} models."
            except Exception as e:
                message += f"\n(Could not fetch models: {e})"

            self.conn_feedback_var.set(f"✔ {message.splitlines()[0]}")
            messagebox.showinfo("Success", message, parent=self)
        else:
            self.conn_feedback_var.set(f"✖ {message}")
            messagebox.showerror("Error", message, parent=self)

    def _save_settings(self):
        """Save settings, harnesses, and actions, then close dialog."""
        self.settings.provider = self.provider_var.get()
        self.settings.api_key = self.api_key_var.get()
        self.settings.gemini_api_key = self.gemini_key_var.get()
        self.settings.deepseek_api_key = self.deepseek_key_var.get()
        self.settings.ollama_url = self.ollama_url_var.get()
        self.settings.cli_command = self.cli_cmd_var.get().strip()
        self.settings.agy_path = self.agy_path_var.get().strip()
        self.settings.agy_effort = self.agy_effort_var.get().strip()
        if self.provider_var.get() in ('agy', 'antigravity'):
            self.settings.agy_model = self.model_var.get().strip()

        saved_model = self.model_var.get()
        if saved_model != '(managed by CLI)':
            self.settings.model = saved_model
        self.settings.max_tokens = self.max_tokens_var.get()
        self.settings.temperature = self.temp_var.get()
        self.settings.top_p = self.top_p_var.get()
        self.settings.top_k = self.top_k_var.get()
        self.settings.image_max_size = (self.img_size_var.get(), self.img_size_var.get())

        prompt_val = self.system_prompt_text.get(1.0, tk.END).strip()
        for h in self._harnesses:
            if h['name'] == self._active_harness:
                h['prompt'] = prompt_val
                break
        self.settings.prompt_harnesses = self._harnesses
        self.settings.active_harness = self._active_harness
        self.settings.system_prompt = prompt_val

        actions = []
        for w in self.ctx_action_widgets:
            actions.append({
                'name': w['name_var'].get().strip(),
                'prompt': w['prompt_var'].get().strip(),
                'enabled': w['enabled_var'].get(),
            })
        self.settings.context_menu_actions = actions

        if self.settings.save():
            self.result = True
            if self.on_save:
                self.on_save()
            self.destroy()
        else:
            messagebox.showerror("Error", "Failed to save settings.", parent=self)

    def destroy(self):
        """Cleanly destroy settings dialog."""
        super().destroy()


# =============================================================================
# Singleton instances
# =============================================================================

_ai_settings: Optional[AISettings] = None
_chat_history_manager: Optional[ChatHistoryManager] = None


def get_ai_settings() -> AISettings:
    """Get singleton AISettings instance"""
    global _ai_settings
    if _ai_settings is None:
        _ai_settings = AISettings()
    return _ai_settings


def get_chat_history_manager() -> ChatHistoryManager:
    """Get singleton ChatHistoryManager instance"""
    global _chat_history_manager
    if _chat_history_manager is None:
        _chat_history_manager = ChatHistoryManager()
    return _chat_history_manager


# =============================================================================
# Chat Sidebar Widget
# =============================================================================

CHAT_FONT_MIN, CHAT_FONT_MAX, CHAT_FONT_DEFAULT = 8, 24, 10
_SPINNER_FRAMES = '⠋⠙⠹⠸⠼⠴⠦⠧⠇⠏'

# Message separator used by "Edit Chat" mode, e.g.  ──── [user] ────
_HISTORY_DELIM_RE = re.compile(
    r'^\s*[─=\-]{3,}\s*\[\s*(user|assistant|system)\s*\]\s*[─=\-]{3,}\s*$', re.IGNORECASE)


def serialize_history(messages) -> str:
    """Render chat messages as one raw-markdown document for Edit Chat mode."""
    return '\n\n'.join(f'──── [{m.role}] ────\n{m.content}' for m in messages)


def parse_history(text: str, original=None) -> List[ChatMessage]:
    """Parse Edit Chat text back into messages.

    Metadata (timestamp, images) of unchanged messages is preserved by diffing
    against *original*; edited messages keep the metadata of the message they
    replaced; brand-new messages receive a fresh timestamp.
    """
    blocks = []
    role, buf = None, []

    def flush():
        body = '\n'.join(buf).strip('\n').rstrip()
        if body.strip():
            blocks.append((role or 'user', body))

    for line in text.split('\n'):
        m = _HISTORY_DELIM_RE.match(line)
        if m:
            flush()
            role, buf = m.group(1).lower(), []
        else:
            buf.append(line)
    flush()

    orig = list(original or [])
    a = [(m.role, m.content.strip()) for m in orig]
    b = [(r, c.strip()) for r, c in blocks]
    result = [None] * len(blocks)
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == 'equal':
            for k in range(i2 - i1):
                result[j1 + k] = orig[i1 + k]
        elif tag == 'replace':
            for k in range(min(i2 - i1, j2 - j1)):
                o = orig[i1 + k]
                result[j1 + k] = ChatMessage(role=blocks[j1 + k][0], content=blocks[j1 + k][1],
                                             images=o.images, timestamp=o.timestamp)
    for j, (r, c) in enumerate(blocks):
        if result[j] is None:
            result[j] = ChatMessage(role=r, content=c)
    return result


def _hex_luminance(hex_color: str) -> float:
    c = (hex_color or '').lstrip('#')
    if len(c) == 6:
        try:
            r, g, b = int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)
            return (0.299 * r + 0.587 * g + 0.114 * b) / 255.0
        except ValueError:
            pass
    return 1.0


def make_chat_palette(theme: Optional[Dict[str, Any]] = None) -> Dict[str, str]:
    """Derive the chat colour palette (light or dark) from the application theme."""
    theme = theme or {}
    bg = theme.get('visual_bg') or '#ffffff'
    dark = _hex_luminance(bg) < 0.5
    if dark:
        pal = dict(
            dark=True, panel='#1e1136', display_bg=bg, text=theme.get('visual_fg') or '#e6e8ee',
            muted='#94a3b8', border='#3b1d6e', input_bg='#2a1a40', input_fg='#f5f3ff',
            hdr_user_bg='#3b1d6e', hdr_ai_bg='#231a38', hdr_sys_bg='#2a1a40',
            acc_user='#c084fc', acc_ai='#a78bfa', acc_sys='#c4b5fd', err='#f87171',
            btn_bg='#3b1d6e', btn_fg='#f5f3ff', btn_hover='#4c1d95',
            accent='#9333ea', accent_fg='#ffffff', accent_hover='#a855f7',
            code_bg='#120b1a', code_fg='#e9d5ff', icode_bg='#2e1065', icode_fg='#f472b6',
            hl_bg='#713f12', hl_fg='#fef9c3', quote_fg='#c4b5fd', quote_bg='#231a38',
            link='#c084fc', table_bg='#231a38')
    else:
        pal = dict(
            dark=False, panel='#f3effa', display_bg=bg, text=theme.get('visual_fg') or '#1a1a1a',
            muted='#6b7280', border='#dcd6e8', input_bg='#ffffff', input_fg='#1a1a1a',
            hdr_user_bg='#ede9fe', hdr_ai_bg='#f5f3ff', hdr_sys_bg='#f3effa',
            acc_user='#5b21b6', acc_ai='#4c1d95', acc_sys='#6b21a8', err='#dc2626',
            btn_bg='#ffffff', btn_fg='#2e1065', btn_hover='#ede9fe',
            accent='#5b21b6', accent_fg='#ffffff', accent_hover='#4c1d95',
            code_bg='#2e1065', code_fg='#faf5ff', icode_bg='#ede9fe', icode_fg='#9333ea',
            hl_bg='#fef08a', hl_fg='#1a1a1a', quote_fg='#4c1d95', quote_bg='#f8f6fc',
            link='#6d28d9', table_bg='#f8f6fc')
    return pal


# Inline markdown for the chat renderer (single line; spans never cross lines)
_CHAT_INLINE_RE = re.compile(
    r'(?P<code>`[^`\n]+`)'
    r'|\*\*\*(?P<bi>[^*\n]+?)\*\*\*'
    r'|\*\*(?!\s)(?P<b>.+?)(?<!\s)\*\*'
    r'|(?<!\w)__(?!\s)(?P<b2>.+?)(?<!\s)__(?!\w)'
    r'|(?<!\*)\*(?![\s*])(?P<i>[^*\n]+?)(?<![\s*])\*(?!\*)'
    r'|(?<!\w)_(?![\s_])(?P<i2>[^_\n]+?)(?<![\s_])_(?!\w)'
    r'|==(?P<hl>[^=\n]+?)=='
    r'|\[(?P<ll>[^\]\n]+)\]\((?P<lu>[^)\s]+)\)'
    r'|(?P<url>https?://[^\s<>)\]]+)'
)
_TABLE_ROW_RE = re.compile(r'^\s*\|.*\|\s*$')
_TABLE_SEP_RE = re.compile(r'^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$')


class ChatSidebar(_TK_FRAME_BASE):
    """
    Collapsible AI chat sidebar widget.

    Provides:
    - Chat input (Shift+Enter / Ctrl+Enter to send)
    - Options to include the current document and/or chat history
    - Animated progress indicator, Stop button and line-buffered live markdown rendering
    - "Edit Chat" mode for editing the raw markdown history
    - Font size controls and a theme-aware message layout
    - File attachment support
    """

    ROLE_LABELS = {'user': 'You', 'assistant': 'AI', 'system': 'System'}

    def __init__(self, parent, get_document_content_callback: Optional[Callable] = None,
                 get_document_images_callback: Optional[Callable] = None,
                 apply_edit_callback: Optional[Callable] = None,
                 insert_at_cursor_callback: Optional[Callable[[str], Any]] = None):
        self._pal = make_chat_palette(None)
        super().__init__(parent, bg=self._pal['panel'])

        self.get_document_content = get_document_content_callback
        self.get_document_images = get_document_images_callback
        self.apply_edit_callback = apply_edit_callback  # Callable(original, replacement, start_idx, end_idx)
        self.insert_at_cursor_callback = insert_at_cursor_callback

        # Settings and state
        self.settings = get_ai_settings()
        self.history_manager = get_chat_history_manager()
        self.current_document_id: Optional[str] = None
        self.llm_client: Optional[LLMClient] = None
        self.is_generating = False
        self.response_queue = queue.Queue()

        # Pending selection for "Transfer to Chat" (keys: text, start_index, end_index)
        self.pending_selection: Optional[Dict[str, str]] = None

        # Attached files storage: normalized attachment dicts + PhotoImage GC retention
        self.attached_files: List[Dict[str, Any]] = []
        self._attachment_thumbs: List[Any] = []

        # Message model (source of truth for display / edit mode / copy buttons)
        self._messages: List[ChatMessage] = []
        self._link_counter = 0

        # Branching state
        self._active_branch_id: str = 'b_main'
        self._gen_branch_id: Optional[str] = None
        self._branch_id_map: Dict[str, str] = {}

        # Context meter refresh debounce
        self._context_refresh_id = None

        # Generation state
        self._gen_id = 0
        self._gen_doc_id: Optional[str] = None
        self._gen_visible = False
        self._gen_t0 = 0.0
        self._cancel = threading.Event()
        self._spin = 0
        self._tick_id = None
        self._pending_active = False
        self._stream_msg: Optional[ChatMessage] = None
        self._stream_buf = ''
        self._stream_text = ''
        self._stream_state: Dict[str, Any] = {}

        # UI state
        self._fs = self.settings.chat_font_size
        self._editing = False
        self._edit_original = ''
        self._themed: list = []   # (widget, {option: palette_key})
        self._font_save_id = None
        self._input_min_lines = 3
        self._input_autogrow_max = 8
        self._input_expanded_lines = 12
        self._input_max_lines = 24
        self._input_height_lines = 3
        self._input_expanded = False
        self._input_manual_height: Optional[int] = None
        self._input_pre_expand_height: Optional[int] = None
        self._drag_start_y: Optional[int] = None
        self._drag_start_lines: int = 3

        # Initialize LLM client
        self._init_llm_client()

        self._setup_ui()
        self._setup_bindings()
        self._configure_tags()
        self._render_all()
        self._refresh_branch_bar()
        self.refresh_context_summary()

        # Start response queue processor
        self._process_queue()

    # ------------------------------------------------------------------ setup

    def _init_llm_client(self):
        """Initialize or reinitialize the LLM client"""
        new_client = get_llm_client(self.settings)
        # For CLI provider: if the command hasn't changed, keep the live session
        if (isinstance(self.llm_client, CliClient)
                and isinstance(new_client, CliClient)
                and self.llm_client.command == new_client.command
                and self.llm_client._is_alive()):
            return
        # Close any existing CLI session before replacing
        if isinstance(self.llm_client, CliClient):
            self.llm_client.close_session()
        self.llm_client = new_client

    def cleanup(self):
        """Release resources (call when the sidebar is destroyed)."""
        try:
            self.commit_edit_mode()
        except Exception:
            pass
        if self._context_refresh_id:
            try:
                self.after_cancel(self._context_refresh_id)
            except Exception:
                pass
            self._context_refresh_id = None
        self._cancel.set()
        if isinstance(self.llm_client, CliClient):
            self.llm_client.close_session()

    def _reg(self, widget, **opts):
        """Register a widget whose options track palette keys, and apply them now."""
        self._themed.append((widget, opts))
        self._apply_widget_colors(widget, opts)
        return widget

    def _apply_widget_colors(self, widget, opts):
        try:
            widget.configure(**{k: self._pal[v] for k, v in opts.items()})
        except tk.TclError:
            pass

    def _recolor(self):
        alive = []
        for widget, opts in self._themed:
            try:
                if widget.winfo_exists():
                    self._apply_widget_colors(widget, opts)
                    alive.append((widget, opts))
            except tk.TclError:
                pass
        self._themed = alive
        if hasattr(self, 'token_meter_label'):
            self.refresh_context_summary()

    def _flat_button(self, parent, text, command, width=None, accent=False, font_size=9):
        kw = dict(text=text, command=command, relief=tk.FLAT, bd=0, cursor='hand2',
                  font=(SANS_FONT, font_size), padx=8, pady=3, takefocus=0)
        if width:
            kw['width'] = width
        btn = tk.Button(parent, **kw)
        if accent:
            self._reg(btn, bg='accent', fg='accent_fg', activebackground='accent_hover',
                      activeforeground='accent_fg', disabledforeground='accent_fg')
        else:
            self._reg(btn, bg='btn_bg', fg='btn_fg', activebackground='btn_hover',
                      activeforeground='btn_fg', disabledforeground='muted')
        return btn

    def _setup_ui(self):
        """Setup the sidebar UI"""
        P = self._pal
        self._reg(self, bg='panel')

        # --- Header: title + model badge --------------------------------------
        header = self._reg(tk.Frame(self), bg='panel')
        header.pack(fill=tk.X, padx=8, pady=(8, 2))
        self._reg(tk.Label(header, text="AI Assistant", font=(SANS_FONT, 12, 'bold')),
                  bg='panel', fg='text').pack(side=tk.LEFT)
        self.badge_label = self._reg(tk.Label(header, text="", font=(SANS_FONT, 8), anchor=tk.E),
                                     bg='panel', fg='muted')
        self.badge_label.pack(side=tk.RIGHT)

        # --- Toolbar: Edit Chat, font size, Clear, Config ---------------------
        bar = self._reg(tk.Frame(self), bg='panel')
        bar.pack(fill=tk.X, padx=8, pady=(0, 6))

        self.edit_var = tk.BooleanVar(value=False)
        self.edit_btn = tk.Checkbutton(
            bar, text="Edit Chat", variable=self.edit_var, command=self._on_edit_toggle,
            indicatoron=False, relief=tk.FLAT, bd=0, cursor='hand2', takefocus=0,
            font=(SANS_FONT, 9), padx=8, pady=3)
        self._reg(self.edit_btn, bg='btn_bg', fg='btn_fg', activebackground='btn_hover',
                  activeforeground='btn_fg', selectcolor='accent')
        self.edit_btn.pack(side=tk.LEFT)
        ToolTip(self.edit_btn, "Toggle raw markdown editing mode to directly inspect, edit, or clean up conversation turns.")

        self.font_minus_btn = self._flat_button(bar, "A\u2212", lambda: self._bump_font(-1), width=3)
        self.font_minus_btn.pack(side=tk.LEFT, padx=(8, 1))
        ToolTip(self.font_minus_btn, "Decrease chat typography text size. You can also hold Ctrl and scroll your mouse wheel down.")
        self.font_plus_btn = self._flat_button(bar, "A+", lambda: self._bump_font(1), width=3)
        self.font_plus_btn.pack(side=tk.LEFT, padx=1)
        ToolTip(self.font_plus_btn, "Increase chat typography text size. You can also hold Ctrl and scroll your mouse wheel up.")

        settings_btn = self._flat_button(bar, "Config", self._open_settings)
        settings_btn.pack(side=tk.RIGHT)
        ToolTip(settings_btn, "Open AI Settings to configure providers (AGY, Gemini, Anthropic, DeepSeek, Ollama), API keys, and model parameters.")
        self.clear_btn = self._flat_button(bar, "Clear", self._clear_history)
        self.clear_btn.pack(side=tk.RIGHT, padx=(0, 4))
        ToolTip(self.clear_btn, "Clear conversation history for this document tab to begin a fresh conversation.")

        # --- Branch bar (shown only when > 1 branch exists) -------------------
        self.branch_bar = self._reg(tk.Frame(self), bg='panel')
        self._reg(tk.Label(self.branch_bar, text="Branch:", font=(SANS_FONT, 8)),
                  bg='panel', fg='muted').pack(side=tk.LEFT, padx=(0, 4))
        self.branch_var = tk.StringVar(value="Main")
        self.branch_combo = ttk.Combobox(
            self.branch_bar, textvariable=self.branch_var, width=18, state='readonly'
        )
        self.branch_combo.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.branch_combo.bind('<<ComboboxSelected>>', self._on_branch_combo_select)
        ToolTip(self.branch_combo, "Switch between conversation branches for the active document.")
        self.branch_rename_btn = self._flat_button(
            self.branch_bar, "Rename", self._rename_active_branch, font_size=8
        )
        self.branch_rename_btn.pack(side=tk.LEFT, padx=(4, 2))
        ToolTip(self.branch_rename_btn, "Rename the current conversation branch.")
        self.branch_del_btn = self._flat_button(
            self.branch_bar, "Del", self._delete_active_branch, font_size=8
        )
        self.branch_del_btn.pack(side=tk.LEFT)
        ToolTip(self.branch_del_btn, "Delete the current conversation branch.")

        # --- Display container: chat view <-> raw edit view -------------------
        self.display_container = self._reg(tk.Frame(self), bg='panel')
        self.display_container.pack(fill=tk.BOTH, expand=True, padx=8, pady=0)

        self.chat_display = scrolledtext.ScrolledText(
            self.display_container, wrap=tk.WORD, state=tk.DISABLED, height=15,
            relief=tk.FLAT, bd=0, highlightthickness=1, padx=0, pady=4, cursor='arrow')
        self._reg(self.chat_display, bg='display_bg', fg='text', highlightbackground='border',
                  highlightcolor='border', insertbackground='text')
        self.chat_display.pack(fill=tk.BOTH, expand=True)

        self.edit_banner = self._reg(tk.Frame(self.display_container), bg='hdr_user_bg')
        self.edit_banner_label = self._reg(
            tk.Label(self.edit_banner, text="", font=(SANS_FONT, 8), justify=tk.LEFT,
                     anchor=tk.W, wraplength=250),
            bg='hdr_user_bg', fg='text')
        self.edit_banner_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=6, pady=3)
        self.edit_discard_btn = self._flat_button(self.edit_banner, "Discard", self._discard_edit_mode,
                                                  font_size=8)
        self.edit_discard_btn.pack(side=tk.RIGHT, padx=4, pady=3)

        self.edit_text = scrolledtext.ScrolledText(
            self.display_container, wrap=tk.WORD, undo=True, maxundo=-1, autoseparators=True,
            relief=tk.FLAT, bd=0, highlightthickness=1, padx=8, pady=6)
        self._reg(self.edit_text, bg='input_bg', fg='input_fg', highlightbackground='border',
                  highlightcolor='accent', insertbackground='input_fg')

        # --- Progress bar (indeterminate, shown while generating) -------------
        self.progress = ttk.Progressbar(self, mode='indeterminate', length=100)

        # --- Options ----------------------------------------------------------
        self.options_frame = self._reg(tk.Frame(self), bg='panel')
        self.options_frame.pack(fill=tk.X, padx=8, pady=(6, 0))

        def check(text, var, tip):
            cb = tk.Checkbutton(self.options_frame, text=text, variable=var, font=(SANS_FONT, 9),
                                anchor=tk.W, bd=0, highlightthickness=0, takefocus=0)
            self._reg(cb, bg='panel', fg='text', activebackground='panel', activeforeground='text',
                      selectcolor='input_bg')
            ToolTip(cb, tip)
            return cb

        self.include_doc_var = tk.BooleanVar(value=False)
        self.include_doc_var.trace_add('write', lambda *_: self._schedule_context_refresh(10))
        self.include_doc_cb = check("Include Document", self.include_doc_var,
                                    "Include current document content with your message as contextual grounding for the AI assistant.")
        self.include_doc_cb.pack(side=tk.LEFT, padx=(0, 8))
        self.include_history_var = tk.BooleanVar(value=True)
        self.include_history_var.trace_add('write', lambda *_: self._schedule_context_refresh(10))
        self.include_history_cb = check("Include Chat History", self.include_history_var,
                                        "Include prior messages from this chat session so the AI maintains multi-turn conversation context.")
        self.include_history_cb.pack(side=tk.LEFT)

        harness_row = self._reg(tk.Frame(self), bg='panel')
        harness_row.pack(fill=tk.X, padx=8, pady=(2, 2))
        self._reg(tk.Label(harness_row, text="Harness:", font=(SANS_FONT, 8)),
                  bg='panel', fg='muted').pack(side=tk.LEFT, padx=(2, 4))
        self.harness_quick_var = tk.StringVar(value=self.settings.active_harness)
        self.harness_quick_cb = ttk.Combobox(
            harness_row, textvariable=self.harness_quick_var, width=22,
            state='readonly', values=self.settings.get_harness_names()
        )
        self.harness_quick_cb.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.harness_quick_cb.bind('<<ComboboxSelected>>', self._on_quick_harness_select)
        ToolTip(self.harness_quick_cb, "Switch saved system instruction harness quickly without opening Config.")

        harness_mgr_btn = self._flat_button(
            harness_row, "⚙", lambda: self._open_settings(initial_tab=2), width=3, font_size=8
        )
        harness_mgr_btn.pack(side=tk.LEFT, padx=(4, 0))
        ToolTip(harness_mgr_btn, "Open Harnesses & Actions tab in Config to save, rename, or edit system instructions.")

        limit_row = self._reg(tk.Frame(self), bg='panel')
        limit_row.pack(fill=tk.X, padx=8, pady=(0, 2))
        self._reg(tk.Label(limit_row, text="History sent to the model:", font=(SANS_FONT, 8)),
                  bg='panel', fg='muted').pack(side=tk.LEFT, padx=(2, 4))
        self.history_limit_var = tk.StringVar(value=self._limit_to_text(self.settings.history_limit))
        self.history_limit_cb = ttk.Combobox(limit_row, textvariable=self.history_limit_var, width=5,
                                             state='readonly',
                                             values=('2', '4', '6', '10', '20', '40', 'All'))
        self.history_limit_cb.pack(side=tk.LEFT)
        self.history_limit_cb.bind('<<ComboboxSelected>>', self._on_history_limit_change)
        self._reg(tk.Label(limit_row, text="messages", font=(SANS_FONT, 8)),
                  bg='panel', fg='muted').pack(side=tk.LEFT, padx=4)
        ToolTip(self.history_limit_cb, "Select how many recent conversational turns are included in the prompt context sent to the AI.")

        # --- Context & Token Summary Bar -------------------------------------
        self.context_bar = self._reg(tk.Frame(self), bg='panel')
        self.context_bar.pack(fill=tk.X, padx=8, pady=(0, 2))
        self.context_summary_label = self._reg(
            tk.Label(self.context_bar, text="Context: Prompt only", font=(SANS_FONT, 8), anchor=tk.W),
            bg='panel', fg='muted')
        self.context_summary_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(2, 4))
        self.token_meter_label = self._reg(
            tk.Label(self.context_bar, text="~0 tok", font=(SANS_FONT, 8), anchor=tk.E),
            bg='panel', fg='muted')
        self.token_meter_label.pack(side=tk.RIGHT, padx=(4, 2))
        self.context_tooltip = ToolTip(self.context_bar, "")
        self.context_summary_tooltip = ToolTip(self.context_summary_label, "")
        self.token_meter_tooltip = ToolTip(self.token_meter_label, "")

        # --- Attachments (collapsed when empty) -------------------------------
        self.attachments_frame = self._reg(tk.Frame(self), bg='panel')
        self.attachments_label = self._reg(
            tk.Label(self.attachments_frame, text="", font=(SANS_FONT, 9), anchor=tk.W),
            bg='panel', fg='muted')
        self.attachments_pill_container = self._reg(tk.Frame(self.attachments_frame), bg='panel')
        self.attachments_pill_container.pack(fill=tk.X)

        # --- Drag-to-resize grip above input --------------------------------
        self.input_resize_grip = self._reg(
            tk.Frame(self, height=8, cursor='sb_v_double_arrow'), bg='panel')
        self.input_resize_grip.pack(fill=tk.X, padx=8, pady=(2, 2))
        self.input_resize_grip.pack_propagate(False)
        self._input_grip_bar = self._reg(
            tk.Frame(self.input_resize_grip, width=44, height=3, cursor='sb_v_double_arrow'),
            bg='border')
        self._input_grip_bar.place(relx=0.5, rely=0.5, anchor='center')
        for _gw in (self.input_resize_grip, self._input_grip_bar):
            _gw.bind('<Enter>', self._on_grip_enter)
            _gw.bind('<Leave>', self._on_grip_leave)
            _gw.bind('<ButtonPress-1>', self._on_grip_press)
            _gw.bind('<B1-Motion>', self._on_grip_drag)
            _gw.bind('<ButtonRelease-1>', self._on_grip_release)
            _gw.bind('<Double-Button-1>', lambda e: self._reset_input_height())
        ToolTip(self.input_resize_grip,
                "Drag up or down to resize prompt input box. Double-click to reset to auto-height.")

        # --- Input ------------------------------------------------------------
        self.input_frame = self._reg(tk.Frame(self), bg='panel')
        self.input_frame.pack(fill=tk.X, padx=8, pady=(0, 4))
        btn_frame = self._reg(tk.Frame(self.input_frame), bg='panel')
        btn_frame.pack(side=tk.RIGHT, fill=tk.Y)

        input_box_wrap = self._reg(tk.Frame(self.input_frame), bg='panel')
        input_box_wrap.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.input_scrollbar = ttk.Scrollbar(input_box_wrap, orient=tk.VERTICAL)
        self.input_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.input_text = tk.Text(
            input_box_wrap, height=self._input_min_lines, wrap=tk.WORD, relief=tk.FLAT, bd=0,
            highlightthickness=1, padx=8, pady=6, undo=True,
            yscrollcommand=self.input_scrollbar.set)
        self._reg(self.input_text, bg='input_bg', fg='input_fg', highlightbackground='border',
                  highlightcolor='accent', insertbackground='input_fg')
        self.input_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.input_scrollbar.config(command=self.input_text.yview)

        self.input_hint = tk.Label(self.input_text, text="Message\u2026   Shift+Enter to send",
                                   anchor=tk.W, cursor='xterm')
        self._reg(self.input_hint, bg='input_bg', fg='muted')
        self.input_hint.place(x=9, y=6)
        self.input_hint.bind('<Button-1>', lambda e: self.input_text.focus_set())
        self.input_hint.bind('<Button-3>', lambda e: self._show_text_widget_context_menu(self.input_text, e))

        self.expand_input_btn = self._flat_button(btn_frame, "\u2922", self._toggle_input_expand, width=6)
        self.expand_input_btn.pack(side=tk.TOP, padx=(6, 0), pady=(0, 3))
        self.expand_input_tip = ToolTip(
            self.expand_input_btn,
            "Expand prompt input box for longer messages (or drag handle above).")
        self.attach_btn = self._flat_button(btn_frame, "Attach", self._attach_file, width=6)
        self.attach_btn.pack(side=tk.TOP, padx=(6, 0), pady=(0, 3))
        ToolTip(self.attach_btn, "Attach images, documents (PDF/DOCX/XLSX/PPTX), or text/code files (or paste images directly with Ctrl+V).")
        self.send_btn = self._flat_button(btn_frame, "Send", self._send_message, width=6, accent=True)
        self.send_btn.pack(side=tk.TOP, padx=(6, 0))
        self.send_btn_tip = ToolTip(self.send_btn, "Submit your prompt message to the AI assistant (Shift+Enter or Ctrl+Enter). Click while generating to stop.")

        # --- Selection indicator (shown when text is transferred from editor) --
        self.selection_indicator_frame = tk.Frame(self, bg='#e8f0fe')
        self.selection_indicator_label = tk.Label(
            self.selection_indicator_frame, text="", bg='#e8f0fe', fg='#1a73e8',
            font=(SANS_FONT, 9), anchor=tk.W, cursor='hand2')
        self.selection_indicator_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5, pady=2)
        self.selection_clear_btn = ttk.Button(
            self.selection_indicator_frame, text="\u2715", width=2,
            command=self._clear_pending_selection)
        self.selection_clear_btn.pack(side=tk.RIGHT, padx=(0, 5), pady=2)

        # --- Status -----------------------------------------------------------
        self.status_label = self._reg(
            tk.Label(self, text="Ready", font=(SANS_FONT, 9), anchor=tk.W),
            bg='panel', fg='muted')
        self.status_label.pack(fill=tk.X, padx=10, pady=(0, 6))

        self._update_badge()
        self._apply_input_fonts()

    def _setup_bindings(self):
        """Setup keyboard bindings"""
        # Shift+Enter to send, regular Enter for newline
        self.input_text.bind('<Shift-Return>', self._on_shift_enter)
        # Ctrl+Enter also sends for convenience
        self.input_text.bind('<Control-Return>', self._on_shift_enter)
        for seq in ('<KeyRelease>', '<FocusIn>', '<FocusOut>'):
            self.input_text.bind(seq, lambda e: self._update_hint(), add='+')
        self.input_text.bind('<KeyRelease>', self._auto_resize_input, add='+')
        self.input_text.bind('<KeyRelease>', lambda e: self._schedule_context_refresh(), add='+')
        self.input_text.bind('<Control-v>', self._on_input_paste)
        self.input_text.bind('<Control-V>', self._on_input_paste)
        self.input_text.bind('<<Paste>>', lambda e: (self.after_idle(self._auto_resize_input), self._schedule_context_refresh()), add='+')
        self.input_text.bind('<Configure>', self._auto_resize_input, add='+')
        for widget in (self.chat_display, self.edit_text, self.input_text):
            widget.bind('<Control-MouseWheel>', self._on_ctrl_wheel)

        # Clipboard copy & right-click context menus in chat display and input/edit boxes
        self.chat_display.bind('<Button-1>', lambda e: self.chat_display.focus_set(), add='+')
        self.chat_display.bind('<Control-c>', self._on_chat_display_copy)
        self.chat_display.bind('<Control-C>', self._on_chat_display_copy)
        self.chat_display.bind('<<Copy>>', self._on_chat_display_copy)
        self.chat_display.bind('<Control-a>', self._on_chat_display_select_all)
        self.chat_display.bind('<Control-A>', self._on_chat_display_select_all)
        self.chat_display.bind('<Button-3>', self._show_chat_display_context_menu)
        self.input_text.bind('<Button-3>', lambda e, w=self.input_text: self._show_text_widget_context_menu(w, e))
        self.edit_text.bind('<Button-3>', lambda e, w=self.edit_text: self._show_text_widget_context_menu(w, e))

    # ---------------------------------------------------------------- theming

    def apply_theme(self, theme: Optional[Dict[str, Any]]):
        """Re-style the chat from the application theme (light/dark aware)."""
        self._pal = make_chat_palette(theme)
        self._recolor()
        self._configure_tags()
        if not self.is_generating and not self._editing:
            self._render_all()

    def _configure_tags(self):
        """(Re)configure all chat text tags for the current palette and font size."""
        w, P, S = self.chat_display, self._pal, self._fs
        sans, mono = SANS_FONT, MONO_FONT
        pad = 12

        def f(size, *style):
            return (sans, size, *style) if style else (sans, size)

        w.configure(font=f(S))
        # Base text (all message text carries 'body' for margins / spacing)
        w.tag_configure('body', font=f(S), foreground=P['text'], lmargin1=pad, lmargin2=pad,
                        rmargin=pad, spacing1=1, spacing3=2)
        w.tag_configure('md_blank', font=f(max(4, S // 2)))
        w.tag_configure('gap', font=f(-6), background=P['display_bg'])
        # Role header bands (solid, full width)
        for role, bg_key, acc_key in (('user', 'hdr_user_bg', 'acc_user'),
                                      ('assistant', 'hdr_ai_bg', 'acc_ai'),
                                      ('system', 'hdr_sys_bg', 'acc_sys')):
            w.tag_configure(f'hdr_{role}', font=f(max(7, S - 1), 'bold'), foreground=P[acc_key],
                            background=P[bg_key], lmargin1=pad, lmargin2=pad, rmargin=pad,
                            lmargincolor=P[bg_key], rmargincolor=P[bg_key],
                            spacing1=2, spacing3=2)
            w.tag_configure(f'hdrtime_{role}', font=f(max(6, S - 2)), foreground=P['muted'],
                            background=P[bg_key])
        w.tag_configure('empty', font=f(S), foreground=P['muted'], justify='center',
                        spacing1=40, lmargin1=20, lmargin2=20, rmargin=20)
        w.tag_configure('pending', font=f(S, 'italic'), foreground=P['muted'])
        w.tag_configure('md_tail', font=f(S), foreground=P['text'])
        w.tag_configure('md_sys', font=f(max(7, S - 1), 'italic'), foreground=P['muted'])
        w.tag_configure('md_err', font=f(S), foreground=P['err'])
        # Headings
        for n, delta in ((1, 5), (2, 3), (3, 1)):
            w.tag_configure(f'md_h{n}', font=f(S + delta, 'bold'), foreground=P['text'],
                            spacing1=8 if n == 1 else 6, spacing3=3)
        # Lists / quotes / rules / tables
        for d in range(4):
            first = pad + 6 + d * 18
            w.tag_configure(f'md_list{d}', lmargin1=first, lmargin2=first + 16, spacing1=1, spacing3=1)
        w.tag_configure('md_quote', font=f(S, 'italic'), foreground=P['quote_fg'], background=P['quote_bg'],
                        lmargin1=pad + 8, lmargin2=pad + 8)
        w.tag_configure('md_hr', foreground=P['muted'], font=f(max(6, S - 3)))
        w.tag_configure('md_table', font=(mono, max(7, S - 1)), background=P['table_bg'],
                        foreground=P['text'], lmargin1=pad + 4, lmargin2=pad + 4, spacing1=0, spacing3=0)
        w.tag_configure('md_table_head', font=(mono, max(7, S - 1), 'bold'))
        # Code
        w.tag_configure('md_code_block', font=(mono, max(7, S - 1)), background=P['code_bg'],
                        foreground=P['code_fg'], lmargin1=pad + 6, lmargin2=pad + 6, rmargin=pad,
                        spacing1=0, spacing3=0)
        w.tag_configure('md_code_inline', font=(mono, max(7, S - 1)), background=P['icode_bg'],
                        foreground=P['icode_fg'])
        # Inline styles (created last so they take priority over block tags)
        w.tag_configure('md_bold', font=f(S, 'bold'))
        w.tag_configure('md_italic', font=f(S, 'italic'))
        w.tag_configure('md_bolditalic', font=f(S, 'bold', 'italic'))
        w.tag_configure('md_highlight', background=P['hl_bg'], foreground=P['hl_fg'])
        w.tag_configure('md_link', foreground=P['link'], underline=True)
        # Copy buttons embedded in headers
        for name in w.window_names():
            try:
                w.nametowidget(name).configure(font=f(max(7, S - 2)))
            except (tk.TclError, KeyError):
                pass
        self._apply_input_fonts()

    def _apply_input_fonts(self):
        S = self._fs
        self.input_text.configure(font=(SANS_FONT, S))
        self.input_hint.configure(font=(SANS_FONT, S))
        self.edit_text.configure(font=(MONO_FONT, max(8, S - 1)))
        self.edit_banner_label.configure(font=(SANS_FONT, max(7, S - 2)))
        self.after_idle(self._auto_resize_input)

    def _update_hint(self):
        empty = not self.input_text.get('1.0', 'end-1c').strip()
        if empty:
            self.input_hint.place(x=9, y=6)
        else:
            self.input_hint.place_forget()

    def _input_line_px(self) -> int:
        try:
            fobj = font.Font(font=self.input_text.cget('font'))
            return max(12, int(fobj.metrics('linespace') or 18))
        except Exception:
            return 18

    def _max_allowed_input_lines(self) -> int:
        try:
            sidebar_h = self.winfo_height()
            disp_h = self.display_container.winfo_height()
            inp_h = self.input_text.winfo_height()
        except Exception:
            return self._input_max_lines
        if sidebar_h <= 260 or disp_h <= 1 or inp_h <= 1:
            return self._input_max_lines
        line_px = self._input_line_px()
        avail_px = max(0, (disp_h + inp_h) - 120)
        max_by_space = int(avail_px // max(12, line_px))
        return max(self._input_min_lines, min(self._input_max_lines, max_by_space))

    def _clamp_input_lines(self, lines: int) -> int:
        return max(self._input_min_lines, min(self._max_allowed_input_lines(), int(lines)))

    def _set_input_height(self, lines: int):
        clamped = self._clamp_input_lines(lines)
        if clamped != self._input_height_lines:
            self._input_height_lines = clamped
            self.input_text.configure(height=clamped)

    def _sync_expand_btn(self):
        if self._input_expanded:
            self.expand_input_btn.configure(text="\u2921")
            if getattr(self, 'expand_input_tip', None):
                self.expand_input_tip.set_text("Collapse prompt input box back to compact height.")
        else:
            self.expand_input_btn.configure(text="\u2922")
            if getattr(self, 'expand_input_tip', None):
                self.expand_input_tip.set_text(
                    "Expand prompt input box for longer messages (or drag handle above).")

    def _toggle_input_expand(self):
        if not self._input_expanded:
            self._input_pre_expand_height = self._input_manual_height
            self._input_expanded = True
            self._set_input_height(self._input_expanded_lines)
        else:
            self._input_expanded = False
            self._input_manual_height = self._input_pre_expand_height
            if self._input_manual_height is not None:
                self._set_input_height(self._input_manual_height)
            else:
                self._auto_resize_input(force=True)
        self._sync_expand_btn()
        self.input_text.focus_set()

    def _reset_input_height(self):
        self._input_manual_height = None
        self._input_pre_expand_height = None
        self._input_expanded = False
        self._sync_expand_btn()
        self._auto_resize_input(force=True)

    def _on_grip_enter(self, event=None):
        try:
            self._input_grip_bar.configure(bg=self._pal['accent'])
        except tk.TclError:
            pass

    def _on_grip_leave(self, event=None):
        if self._drag_start_y is None:
            try:
                self._input_grip_bar.configure(bg=self._pal['border'])
            except tk.TclError:
                pass

    def _on_grip_press(self, event):
        self._drag_start_y = event.y_root
        self._drag_start_lines = self._input_height_lines
        try:
            self._input_grip_bar.configure(bg=self._pal['accent'])
        except tk.TclError:
            pass

    def _on_grip_drag(self, event):
        if self._drag_start_y is None:
            return
        line_px = self._input_line_px()
        delta_lines = round((self._drag_start_y - event.y_root) / max(12, line_px))
        target = self._clamp_input_lines(self._drag_start_lines + delta_lines)
        self._input_manual_height = target
        self._input_expanded = (target >= self._input_expanded_lines)
        self._set_input_height(target)
        self._sync_expand_btn()

    def _on_grip_release(self, event=None):
        self._drag_start_y = None
        self._on_grip_leave()

    def _auto_resize_input(self, event=None, force: bool = False):
        if not force and (self._input_expanded or self._input_manual_height is not None):
            max_allowed = self._max_allowed_input_lines()
            if self._input_height_lines > max_allowed:
                self._set_input_height(max_allowed)
            return
        raw_text = self.input_text.get('1.0', 'end-1c')
        raw_lines = raw_text.count('\n') + 1 if raw_text else 1
        disp_lines = 1
        try:
            cnt = self.input_text.count('1.0', 'end-1c', 'displaylines')
            if isinstance(cnt, (tuple, list)):
                disp_lines = int(cnt[0]) if cnt else 1
            elif cnt is not None:
                disp_lines = int(cnt)
        except Exception:
            disp_lines = 1
        total_lines = max(raw_lines, disp_lines)
        max_auto = min(self._input_autogrow_max, self._max_allowed_input_lines())
        target = max(self._input_min_lines, min(max_auto, total_lines))
        self._set_input_height(target)

    def _update_badge(self):
        names = {'anthropic': 'Claude', 'gemini': 'Gemini', 'ollama': 'Ollama', 'deepseek': 'DeepSeek',
                 'cli': 'CLI', 'agy': 'Antigravity', 'antigravity': 'Antigravity'}
        prov = names.get(self.settings.provider, self.settings.provider)
        if self.settings.provider == 'cli':
            model = ''
        elif self.settings.provider in ('agy', 'antigravity'):
            model = self.settings.agy_model or self.settings.model or ''
        else:
            model = self.settings.model or ''
        self.badge_label.config(text=f"{prov} \u00b7 {model}" if model else prov)

    # ------------------------------------------------------------- font size

    def _bump_font(self, delta: int):
        self._set_font_size(self._fs + delta)

    def _on_ctrl_wheel(self, event):
        self._bump_font(1 if event.delta > 0 else -1)
        return 'break'

    def _set_font_size(self, size: int):
        size = max(CHAT_FONT_MIN, min(CHAT_FONT_MAX, int(size)))
        if size == self._fs:
            return
        self._fs = size
        self._configure_tags()
        self._flash_status(f"Chat text size: {size} pt")
        # Persist (debounced) without blocking typing/scrolling
        if self._font_save_id:
            self.after_cancel(self._font_save_id)
        self._font_save_id = self.after(600, self._save_font_size)

    def _save_font_size(self):
        self._font_save_id = None
        self.settings.chat_font_size = self._fs
        self.settings.save()

    # -------------------------------------------------------- history options

    @staticmethod
    def _limit_to_text(limit: int) -> str:
        return 'All' if limit <= 0 else str(limit)

    def _on_history_limit_change(self, event=None):
        text = self.history_limit_var.get()
        self.settings.history_limit = 0 if text == 'All' else int(text)
        self.settings.save()
        if self._editing:
            self._update_edit_banner()
        self.refresh_context_summary()

    def _history_for_api(self) -> List[Dict[str, str]]:
        """Trailing history (user/assistant only) honouring the configured limit."""
        hist = [m for m in self._messages if m.role in ('user', 'assistant') and m.content.strip()]
        limit = self.settings.history_limit
        if limit > 0:
            hist = hist[-limit:]
        while hist and hist[0].role != 'user':   # providers require a leading user turn
            hist.pop(0)
        return [{"role": m.role, "content": m.content} for m in hist]

    # ------------------------------------------------------- display helpers

    @contextmanager
    def _writable(self):
        w = self.chat_display
        w.configure(state=tk.NORMAL)
        try:
            yield w
        finally:
            w.configure(state=tk.DISABLED)

    def _flash_status(self, text: str):
        self.status_label.config(text=text)

        def restore():
            if not self.is_generating:
                self.status_label.config(text="Ready")
        self.after(1800, restore)

    def _copy_message(self, idx: int):
        if 0 <= idx < len(self._messages):
            self.clipboard_clear()
            self.clipboard_append(self._messages[idx].content)
            self._flash_status("Copied!")

    def _on_chat_display_copy(self, event=None):
        """Copy highlighted text in read-only chat_display to clipboard."""
        w = self.chat_display
        if w.tag_ranges(tk.SEL):
            sel_text = w.get(tk.SEL_FIRST, tk.SEL_LAST)
            self.clipboard_clear()
            self.clipboard_append(sel_text)
            self._flash_status("Copied selection to clipboard")
            return 'break'
        return None

    def _on_chat_display_select_all(self, event=None):
        """Select all visible text in chat_display."""
        w = self.chat_display
        w.tag_add(tk.SEL, '1.0', 'end-1c')
        return 'break'

    def _get_message_index_at_pos(self, text_index: str) -> Optional[int]:
        """Return message model index covering text_index in chat_display, or None."""
        w = self.chat_display
        for probe in (text_index, f"{text_index} linestart"):
            try:
                tags = w.tag_names(probe)
            except tk.TclError:
                continue
            for t in tags:
                m = re.match(r'^msg_card_(\d+)$', t)
                if m:
                    idx = int(m.group(1))
                    if 0 <= idx < len(self._messages):
                        return idx
        return None

    def _extract_code_block_at_index(self, text_index: str) -> Optional[str]:
        """Extract contiguous md_code_block or md_code_inline text at text_index, if any."""
        w = self.chat_display
        try:
            tags = w.tag_names(text_index)
        except tk.TclError:
            return None
        for tag_name in ('md_code_inline', 'md_code_block'):
            if tag_name in tags:
                rng = w.tag_prevrange(tag_name, f"{text_index}+1c")
                if rng and w.compare(rng[0], '<=', text_index) and w.compare(text_index, '<=', rng[1]):
                    txt = w.get(rng[0], rng[1]).strip('\n')
                    if txt.strip():
                        return txt
        return None

    @staticmethod
    def _extract_balanced_func_formula(line: str) -> Optional[str]:
        """Extract =FUNC(...) using balanced parenthesis depth, ignoring parens inside quotes."""
        m_fn = re.search(r'(?<![\w=])(=[A-Za-z_][A-Za-z0-9_]*\()', line)
        if not m_fn:
            return None
        eq_pos = m_fn.start(1)
        open_pos = m_fn.end(1) - 1
        depth = 0
        in_quote = False
        for i in range(open_pos, len(line)):
            ch = line[i]
            if ch == '"':
                in_quote = not in_quote
            elif not in_quote:
                if ch == '(':
                    depth += 1
                elif ch == ')':
                    depth -= 1
                    if depth == 0:
                        return line[eq_pos:i + 1].strip()
        return None

    def _extract_formula_at_index(self, text_index: str) -> Optional[str]:
        """Extract an Excel/spreadsheet formula (=...) on the line at text_index, if any."""
        w = self.chat_display
        try:
            line = w.get(f"{text_index} linestart", f"{text_index} lineend").strip()
        except tk.TclError:
            return None
        if not line:
            return None
        # Match explicit formula expression such as =SUM(A1:A10) or cell patch like B1: =A1*2
        m_cell = re.match(
            r'^\s*(?:[-*\u2022]\s+)?(?:SET\s+)?(?:[A-Za-z]{1,3}[0-9]+(?::[A-Za-z]{1,3}[0-9]+)?\s*[:=]\s*)(=.+)$',
            line, re.IGNORECASE
        )
        if m_cell:
            cand = m_cell.group(1).strip().strip('`')
            if len(cand) >= 2:
                return cand
        balanced = self._extract_balanced_func_formula(line)
        if balanced:
            return balanced
        m_eq = re.search(r'(?<![\w=])(=[$A-Za-z]{1,3}[0-9]+[^\s,;\n`]*)', line)
        if m_eq:
            return m_eq.group(1).strip().strip('`')
        if line.startswith('=') and len(line) >= 2 and not line.startswith('==='):
            return line.strip('`').strip()
        return None

    def _show_chat_display_context_menu(self, event):
        """Display right-click Copy, Formula/Code Copy, Redo, Delete, and Select All menu."""
        w = self.chat_display
        w.focus_set()
        click_idx = w.index(f"@{event.x},{event.y}")
        has_sel = bool(w.tag_ranges(tk.SEL))
        msg_idx = self._get_message_index_at_pos(click_idx)
        formula_txt = self._extract_formula_at_index(click_idx)
        code_txt = self._extract_code_block_at_index(click_idx)

        def _copy_text(txt: str, label: str):
            self.clipboard_clear()
            self.clipboard_append(txt)
            self._flash_status(label)

        menu = tk.Menu(self, tearoff=0)
        menu.add_command(
            label="Copy (Ctrl+C)",
            state=tk.NORMAL if has_sel else tk.DISABLED,
            command=self._on_chat_display_copy
        )
        if formula_txt:
            preview = formula_txt if len(formula_txt) <= 28 else formula_txt[:25] + "..."
            menu.add_command(
                label=f"Copy Formula ({preview})",
                command=lambda t=formula_txt: _copy_text(t, "Copied formula to clipboard")
            )
        if code_txt and code_txt.strip() != (formula_txt or "").strip():
            lbl = "Copy Inline Code" if 'md_code_inline' in w.tag_names(click_idx) else "Copy Code Block"
            menu.add_command(
                label=lbl,
                command=lambda t=code_txt: _copy_text(t, "Copied code to clipboard")
            )
        menu.add_command(
            label="Copy Entire Message",
            state=tk.NORMAL if msg_idx is not None else tk.DISABLED,
            command=lambda i=msg_idx: self._copy_message(i) if i is not None else None
        )
        if self.insert_at_cursor_callback and (has_sel or (msg_idx is not None and self._messages[msg_idx].role != 'system')):
            menu.add_separator()
            if has_sel:
                menu.add_command(
                    label="\u21b3 Insert Selection at Cursor",
                    command=self._insert_selection_at_cursor,
                )
            if msg_idx is not None and self._messages[msg_idx].role != 'system':
                menu.add_command(
                    label="\u21b3 Insert Message at Cursor",
                    command=lambda i=msg_idx: self._insert_message_at_cursor(i),
                )
        menu.add_separator()
        can_mutate = (msg_idx is not None) and (not self.is_generating) and (self._messages[msg_idx].role != 'system')
        menu.add_command(
            label="\u270e Edit & Fork From Here...",
            state=tk.NORMAL if can_mutate else tk.DISABLED,
            command=lambda i=msg_idx: self._open_fork_dialog(i) if i is not None else None
        )
        menu.add_command(
            label="Redo / Regenerate From Here",
            state=tk.NORMAL if can_mutate else tk.DISABLED,
            command=lambda i=msg_idx: self._redo_from_message(i) if i is not None else None
        )
        menu.add_command(
            label="Delete This Message",
            state=tk.NORMAL if can_mutate else tk.DISABLED,
            command=lambda i=msg_idx: self._delete_message(i) if i is not None else None
        )
        menu.add_separator()
        menu.add_command(label="Select All", command=self._on_chat_display_select_all)

        if TTS_AVAILABLE and get_tts_manager:
            mgr = get_tts_manager()
            menu.add_separator()
            if has_sel:
                menu.add_command(label="\U0001f50a Read Selection Aloud", command=self._speak_selection)
            if msg_idx is not None:
                menu.add_command(
                    label="\U0001f50a Read Message Aloud",
                    command=lambda i=msg_idx: self._speak_message(i),
                )
            if mgr.is_speaking:
                menu.add_command(label="\u23f9 Stop Reading", command=mgr.stop)
            menu.add_command(label="\u2699 Dictation Properties...", command=self._open_dictation_properties)

        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _show_text_widget_context_menu(self, widget: "tk.Text", event):
        """Right-click Cut / Copy / Paste / Select All menu for editable chat Text widgets."""
        has_sel = bool(widget.tag_ranges(tk.SEL))
        is_normal = (str(widget.cget('state')) == tk.NORMAL)
        has_clip = False
        try:
            has_clip = bool(self.clipboard_get())
        except tk.TclError:
            has_clip = False

        def _cut():
            if has_sel and is_normal:
                txt = widget.get(tk.SEL_FIRST, tk.SEL_LAST)
                self.clipboard_clear()
                self.clipboard_append(txt)
                widget.delete(tk.SEL_FIRST, tk.SEL_LAST)
                if widget is self.input_text:
                    self._update_hint()
                    self._auto_resize_input()
                    self._schedule_context_refresh(10)

        def _copy():
            if has_sel:
                txt = widget.get(tk.SEL_FIRST, tk.SEL_LAST)
                self.clipboard_clear()
                self.clipboard_append(txt)

        def _paste():
            if not is_normal:
                return
            try:
                clip = self.clipboard_get()
            except tk.TclError:
                return
            if widget.tag_ranges(tk.SEL):
                widget.delete(tk.SEL_FIRST, tk.SEL_LAST)
            widget.insert(tk.INSERT, clip)
            if widget is self.input_text:
                self._update_hint()
                self._auto_resize_input()
                self._schedule_context_refresh(10)

        def _select_all():
            widget.tag_add(tk.SEL, '1.0', 'end-1c')
            widget.mark_set(tk.INSERT, 'end-1c')

        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Cut", state=tk.NORMAL if (has_sel and is_normal) else tk.DISABLED, command=_cut)
        menu.add_command(label="Copy", state=tk.NORMAL if has_sel else tk.DISABLED, command=_copy)
        menu.add_command(label="Paste", state=tk.NORMAL if (has_clip and is_normal) else tk.DISABLED, command=_paste)
        menu.add_separator()
        menu.add_command(label="Select All", command=_select_all)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _delete_message(self, idx: int):
        """Delete an individual message from chat history and refresh view."""
        if idx is None or idx < 0 or idx >= len(self._messages):
            return
        if self.is_generating:
            self._flash_status("Wait for generation to finish (or press Stop) before deleting")
            return
        if self._editing:
            self._exit_edit_mode(save=False)
        removed = self._messages.pop(idx)
        if self.current_document_id:
            self.history_manager.save_history(
                self._messages, self.current_document_id, branch_id=self._active_branch_id
            )
        self._render_all()
        self._flash_status(f"Deleted {self.ROLE_LABELS.get(removed.role, removed.role)} message")

    def _redo_from_message(self, idx: int):
        """Truncate history at the targeted turn and re-run/regenerate response from that point."""
        if idx is None or idx < 0 or idx >= len(self._messages):
            return
        if self.is_generating:
            self._flash_status("Wait for generation to finish (or press Stop) before redoing")
            return
        if self._editing:
            self._exit_edit_mode(save=False)

        target_role = self._messages[idx].role
        user_idx: Optional[int] = None
        if target_role == 'user':
            user_idx = idx
        else:
            for k in range(idx - 1, -1, -1):
                if self._messages[k].role == 'user':
                    user_idx = k
                    break

        if user_idx is None:
            # No preceding user turn to replay; truncate from idx onward
            self._messages = self._messages[:idx]
            if self.current_document_id:
                self.history_manager.save_history(
                    self._messages, self.current_document_id, branch_id=self._active_branch_id
                )
            self._render_all()
            self._flash_status("Removed message(s) from chat history")
            return

        orig_msg = self._messages[user_idx]
        prompt_to_rerun = orig_msg.content
        orig_images = list(getattr(orig_msg, 'images', None) or [])

        if (prompt_to_rerun and prompt_to_rerun.strip()) or orig_images:
            if not self._provider_ready():
                return
            self._messages = self._messages[:user_idx]
            if self.current_document_id:
                self.history_manager.save_history(
                    self._messages, self.current_document_id, branch_id=self._active_branch_id
                )
            self._render_all()
            self._dispatch_message(prompt_to_rerun or "", images=orig_images)
        else:
            self._messages = self._messages[:user_idx]
            if self.current_document_id:
                self.history_manager.save_history(
                    self._messages, self.current_document_id, branch_id=self._active_branch_id
                )
            self._render_all()
            self._flash_status("Rolled back to selected turn")

    def _speak_message(self, idx: int):
        """Read a single chat message aloud using local Reverb-TTS (or stop if currently reading it)."""
        if not TTS_AVAILABLE or not get_tts_manager:
            self._flash_status("Local TTS unavailable")
            return
        if not REVERB_TTS_AVAILABLE:
            self._flash_status("Reverb-TTS not installed (pip install reverb-tts)")
            return
        if idx is None or idx < 0 or idx >= len(self._messages):
            return
        mgr = get_tts_manager()
        tag = f"chat_msg_{idx}"
        if mgr.is_speaking and mgr.current_tag == tag:
            mgr.stop()
            return
        content = self._messages[idx].content
        if not content or not content.strip():
            return
        mgr.speak(content, clean_markdown=True, tag=tag)

    def _speak_selection(self):
        """Read currently highlighted text inside chat_display aloud."""
        if not TTS_AVAILABLE or not get_tts_manager:
            return
        if not REVERB_TTS_AVAILABLE:
            self._flash_status("Reverb-TTS not installed (pip install reverb-tts)")
            return
        w = self.chat_display
        if not w.tag_ranges(tk.SEL):
            return
        sel = w.get(tk.SEL_FIRST, tk.SEL_LAST).strip()
        if sel:
            get_tts_manager().speak(sel, clean_markdown=False, tag="chat_sel")

    def _open_dictation_properties(self):
        """Open Dictation Properties dialog from the chat sidebar."""
        if not TTS_AVAILABLE or not DictationPropertiesDialog:
            self._flash_status("Local TTS unavailable")
            return
        top = self.winfo_toplevel()
        DictationPropertiesDialog(top, manager=get_tts_manager(), theme=getattr(top, "theme", None))

    def _clear_display(self):
        """Clear the chat display (does not touch stored history)."""
        with self._writable() as w:
            w.delete('1.0', tk.END)

    def _render_all(self):
        """Redraw every stored message from the model (history load, theme, edit exit)."""
        y = self.chat_display.yview()[0]
        self._clear_display()
        if not self._messages:
            self._draw_empty_state()
        for idx, msg in enumerate(self._messages):
            self._draw_message(msg.role, msg.content, msg.timestamp, idx)
        self.chat_display.update_idletasks()
        self.chat_display.yview_moveto(1.0 if y > 0.98 or y == 0.0 else y)
        self.refresh_context_summary()

    def _draw_empty_state(self):
        with self._writable() as w:
            w.insert(tk.END, "Ask about this document, or select text in the editor and use "
                             "\u201cTransfer to Chat\u201d.\n", ('empty',))

    def _remove_empty_state(self):
        rng = self.chat_display.tag_ranges('empty')
        if rng:
            with self._writable() as w:
                w.delete(rng[0], rng[1])

    @staticmethod
    def _format_time(ts: str) -> str:
        try:
            return datetime.fromisoformat(ts).strftime('%H:%M')
        except Exception:
            return ''

    def _draw_header(self, role: str, ts: str, idx: Optional[int]):
        """Solid role band: label, time and action buttons; carries '_last_card_start' mark."""
        P = self._pal
        bg_key = {'user': 'hdr_user_bg', 'assistant': 'hdr_ai_bg'}.get(role, 'hdr_sys_bg')
        with self._writable() as w:
            if w.compare('end-1c', '>', '1.0'):
                w.insert(tk.END, '\n', ('gap',))
            start = w.index('end-1c')
            w.mark_set('_last_card_start', start)
            w.mark_gravity('_last_card_start', tk.LEFT)
            w.insert(tk.END, f"{self.ROLE_LABELS.get(role, role)}")
            label_end = w.index('end-1c')
            tstr = self._format_time(ts)
            if tstr:
                w.insert(tk.END, f"   {tstr}")
            time_end = w.index('end-1c')
            w.insert(tk.END, "  ")
            if idx is not None and role != 'system':
                btn = tk.Button(w, text="\u29c9 Copy", relief=tk.FLAT, bd=0, cursor='hand2', takefocus=0,
                                font=(SANS_FONT, max(7, self._fs - 2)), padx=4, pady=0,
                                bg=P[bg_key], fg=P['muted'], activebackground=P[bg_key],
                                activeforeground=P['accent'],
                                command=lambda i=idx: self._copy_message(i))
                w.window_create(tk.END, window=btn)
                if TTS_AVAILABLE and get_tts_manager:
                    w.insert(tk.END, " ")
                    spk_btn = tk.Button(
                        w, text="\U0001f50a", relief=tk.FLAT, bd=0, cursor='hand2', takefocus=0,
                        font=(SANS_FONT, max(7, self._fs - 2)), padx=3, pady=0,
                        bg=P[bg_key], fg=P['muted'], activebackground=P[bg_key],
                        activeforeground=P['accent'],
                        command=lambda i=idx: self._speak_message(i),
                    )
                    w.window_create(tk.END, window=spk_btn)
                    ToolTip(spk_btn, "Read this message aloud using Reverb-TTS (click again to stop)")
                if role == 'assistant' and self.apply_edit_callback:
                    w.insert(tk.END, " ")
                    rev_btn = tk.Button(
                        w, text="\u21c4 Review & Apply", relief=tk.FLAT, bd=0, cursor='hand2', takefocus=0,
                        font=(SANS_FONT, max(7, self._fs - 2)), padx=4, pady=0,
                        bg=P[bg_key], fg=P['accent'], activebackground=P[bg_key],
                        activeforeground=P['text'],
                        command=lambda i=idx: self._review_and_apply_message(i)
                    )
                    w.window_create(tk.END, window=rev_btn)
                if role == 'assistant' and self.insert_at_cursor_callback:
                    w.insert(tk.END, " ")
                    ins_btn = tk.Button(
                        w, text="\u21b3 Insert", relief=tk.FLAT, bd=0, cursor='hand2', takefocus=0,
                        font=(SANS_FONT, max(7, self._fs - 2)), padx=4, pady=0,
                        bg=P[bg_key], fg=P['accent'], activebackground=P[bg_key],
                        activeforeground=P['text'],
                        command=lambda i=idx: self._insert_message_at_cursor(i)
                    )
                    w.window_create(tk.END, window=ins_btn)
                    ToolTip(ins_btn, "Insert this AI reply into the active document at the cursor (or active cell)")
                if role == 'user':
                    w.insert(tk.END, " ")
                    fork_btn = tk.Button(
                        w, text="\u270e Fork", relief=tk.FLAT, bd=0, cursor='hand2', takefocus=0,
                        font=(SANS_FONT, max(7, self._fs - 2)), padx=4, pady=0,
                        bg=P[bg_key], fg=P['muted'], activebackground=P[bg_key],
                        activeforeground=P['accent'],
                        command=lambda i=idx: self._open_fork_dialog(i)
                    )
                    w.window_create(tk.END, window=fork_btn)
                    ToolTip(fork_btn, "Edit & fork a new conversation branch from this message without losing history")
                w.insert(tk.END, " ")
                redo_btn = tk.Button(
                    w, text="\u21bb Redo", relief=tk.FLAT, bd=0, cursor='hand2', takefocus=0,
                    font=(SANS_FONT, max(7, self._fs - 2)), padx=4, pady=0,
                    bg=P[bg_key], fg=P['muted'], activebackground=P[bg_key],
                    activeforeground=P['accent'],
                    command=lambda i=idx: self._redo_from_message(i)
                )
                w.window_create(tk.END, window=redo_btn)
                ToolTip(redo_btn, "Re-run conversation from this turn onward")
                w.insert(tk.END, " ")
                del_btn = tk.Button(
                    w, text="\u2715", relief=tk.FLAT, bd=0, cursor='hand2', takefocus=0,
                    font=(SANS_FONT, max(7, self._fs - 2)), padx=4, pady=0,
                    bg=P[bg_key], fg=P['muted'], activebackground=P[bg_key],
                    activeforeground=P['err'],
                    command=lambda i=idx: self._delete_message(i)
                )
                w.window_create(tk.END, window=del_btn)
                ToolTip(del_btn, "Delete this message from chat history")
                if self.current_document_id:
                    siblings = self.history_manager.get_turn_siblings(
                        idx, self._messages, self._active_branch_id, self.current_document_id
                    )
                    if len(siblings) > 1 and self._active_branch_id in siblings:
                        pos = siblings.index(self._active_branch_id) + 1
                        total = len(siblings)
                        prev_id = siblings[(pos - 2) % total]
                        next_id = siblings[pos % total]
                        w.insert(tk.END, " ")
                        prev_btn = tk.Button(
                            w, text="\u25c0", relief=tk.FLAT, bd=0, cursor='hand2', takefocus=0,
                            font=(SANS_FONT, max(7, self._fs - 2)), padx=2, pady=0,
                            bg=P[bg_key], fg=P['muted'], activebackground=P[bg_key],
                            activeforeground=P['accent'],
                            command=lambda bid=prev_id: self._switch_branch(bid)
                        )
                        w.window_create(tk.END, window=prev_btn)
                        ToolTip(prev_btn, "Switch to previous branch at this turn")
                        w.insert(tk.END, f" {pos}/{total} ")
                        next_btn = tk.Button(
                            w, text="\u25b6", relief=tk.FLAT, bd=0, cursor='hand2', takefocus=0,
                            font=(SANS_FONT, max(7, self._fs - 2)), padx=2, pady=0,
                            bg=P[bg_key], fg=P['muted'], activebackground=P[bg_key],
                            activeforeground=P['accent'],
                            command=lambda bid=next_id: self._switch_branch(bid)
                        )
                        w.window_create(tk.END, window=next_btn)
                        ToolTip(next_btn, "Switch to next branch at this turn")
            w.insert(tk.END, '\n')
            end = w.index('end-1c')
            w.tag_add(f'hdr_{role}', start, end)
            w.tag_add(f'hdrtime_{role}', label_end, time_end)

    def _draw_message(self, role: str, text: str, ts: str, idx: Optional[int]):
        self._draw_header(role, ts, idx)
        if role == 'system':
            with self._writable() as w:
                tag = 'md_err' if 'error' in text.lower() else 'md_sys'
                w.insert(tk.END, text + '\n', ('body', tag))
        else:
            self._render_markdown(text, buffer_tables=True)
        if idx is not None:
            with self._writable() as w:
                s_idx = w.index('_last_card_start') if '_last_card_start' in w.mark_names() else '1.0'
                w.tag_add(f'msg_card_{idx}', s_idx, w.index('end-1c'))

    def _add_chat_message(self, role: str, content: str, streaming: bool = False):
        """Display a transient note (e.g. errors). Not stored in history."""
        self._remove_empty_state()
        self._draw_message(role, content, datetime.now().isoformat(), None)
        self.chat_display.see(tk.END)

    # -------------------------------------------------------- markdown render

    def _render_markdown(self, text: str, buffer_tables: bool):
        state: Dict[str, Any] = {'in_code': False, 'table': []}
        with self._writable():
            for line in text.split('\n'):
                self._render_line(line, state, buffer_tables)
            self._flush_table(state)

    def _render_line(self, line: str, st: Dict[str, Any], buffer_tables: bool = False):
        """Render one complete markdown line at the end of the display (caller holds _writable)."""
        w = self.chat_display
        s = line.strip()

        if buffer_tables and not st['in_code'] and _TABLE_ROW_RE.match(line):
            st.setdefault('table', []).append(line)
            return
        if st.get('table'):
            self._flush_table(st)

        if s.startswith('```'):
            st['in_code'] = not st['in_code']
            return
        if st['in_code']:
            w.insert(tk.END, (line if line else ' ') + '\n', ('body', 'md_code_block'))
            return
        if not s:
            w.insert(tk.END, '\n', ('body', 'md_blank'))
            return

        hm = re.match(r'^(#{1,6})\s+(.*)$', s)
        if hm:
            tag = f'md_h{min(len(hm.group(1)), 3)}'
            self._inline(hm.group(2), ('body', tag), heading=True)
            w.insert(tk.END, '\n', ('body', tag))
            return
        if re.match(r'^(-{3,}|\*{3,}|_{3,})$', s):
            w.insert(tk.END, '\u2500' * 22 + '\n', ('body', 'md_hr'))
            return
        if s.startswith('>'):
            base = ('body', 'md_quote')
            self._inline(s.lstrip('>').strip(), base)
            w.insert(tk.END, '\n', base)
            return
        if _TABLE_ROW_RE.match(line):          # streaming: unaligned monospace row
            if not _TABLE_SEP_RE.match(line):
                w.insert(tk.END, s + '\n', ('body', 'md_table'))
            return
        lm = re.match(r'^(\s*)([-*+]|\d+[.)])\s+(.*)$', line)
        if lm:
            expanded = lm.group(1).expandtabs(4)
            depth = max(0, min(3, len(expanded) // 2))
            marker = lm.group(2)
            if marker[0].isdigit():
                shown = marker
            else:
                shown = ('\u2022', '\u25e6', '\u25aa', '\u25aa')[depth]
            base = ('body', f'md_list{depth}')
            w.insert(tk.END, shown + ' ', base)
            self._inline(lm.group(3), base)
            w.insert(tk.END, '\n', base)
            return

        base = ('body',)
        self._inline(line.strip() if line.startswith(' ') else line, base)
        w.insert(tk.END, '\n', base)

    def _flush_table(self, st: Dict[str, Any]):
        """Render buffered pipe-table rows as an aligned monospace block."""
        rows = st.get('table') or []
        st['table'] = []
        if not rows:
            return
        w = self.chat_display
        parsed, header_done = [], False
        for r in rows:
            if _TABLE_SEP_RE.match(r):
                header_done = True
                parsed.append(None)
                continue
            cells = [re.sub(r'(\*\*|__|`)', '', c.strip()) for c in r.strip().strip('|').split('|')]
            parsed.append(cells)
        data = [c for c in parsed if c is not None]
        if not data:
            return
        ncols = max(len(c) for c in data)
        widths = [0] * ncols
        for cells in data:
            for i, c in enumerate(cells):
                widths[i] = max(widths[i], len(c))
        first = True
        for cells in parsed:
            if cells is None:
                rule = '\u2500\u253c\u2500'.join('\u2500' * wd for wd in widths)
                w.insert(tk.END, '\u2500' + rule + '\u2500\n', ('body', 'md_table'))
                continue
            padded = [(cells[i] if i < len(cells) else '').ljust(widths[i]) for i in range(ncols)]
            tags = ('body', 'md_table', 'md_table_head') if (first and header_done) else ('body', 'md_table')
            w.insert(tk.END, ' ' + ' \u2502 '.join(padded) + ' \n', tags)
            first = False

    def _inline(self, text: str, base: tuple, heading: bool = False):
        """Insert one line of text with inline markdown styling (caller holds _writable)."""
        w = self.chat_display
        pos = 0

        def put(s, *extra):
            if s:
                w.insert(tk.END, s, base + tuple(extra))

        for m in _CHAT_INLINE_RE.finditer(text):
            put(text[pos:m.start()])
            kind = m.lastgroup
            if m.group('code'):
                put(m.group('code')[1:-1], 'md_code_inline')
            elif m.group('bi') is not None:
                put(m.group('bi'), *(() if heading else ('md_bolditalic',)))
            elif m.group('b') is not None or m.group('b2') is not None:
                put(m.group('b') or m.group('b2'), *(() if heading else ('md_bold',)))
            elif m.group('i') is not None or m.group('i2') is not None:
                put(m.group('i') or m.group('i2'), *(() if heading else ('md_italic',)))
            elif m.group('hl') is not None:
                put(m.group('hl'), 'md_highlight')
            elif m.group('ll') is not None:
                self._insert_link(m.group('ll'), m.group('lu'), base)
            elif m.group('url') is not None:
                url = m.group('url')
                trail = ''
                while url and url[-1] in '.,;:!?':
                    trail = url[-1] + trail
                    url = url[:-1]
                self._insert_link(url, url, base)
                put(trail)
            pos = m.end()
        put(text[pos:])

    def _insert_link(self, label: str, url: str, base: tuple):
        w = self.chat_display
        self._link_counter += 1
        tag = f'lnk{self._link_counter}'
        w.insert(tk.END, label, base + ('md_link', tag))
        w.tag_bind(tag, '<Button-1>', lambda e, u=url: _safe_open_url(u))
        w.tag_bind(tag, '<Enter>', lambda e: w.configure(cursor='hand2'))
        w.tag_bind(tag, '<Leave>', lambda e: w.configure(cursor='arrow'))

    # ----------------------------------------------------------- send / stream

    def _on_shift_enter(self, event):
        """Handle Shift+Enter - send message"""
        if not self.is_generating and not self._editing:
            self._send_message()
        return 'break'  # Prevent default newline

    def _provider_ready(self) -> bool:
        """Validate provider configuration, reporting problems as system notes."""
        if not self.llm_client:
            self._init_llm_client()
            if not self.llm_client:
                self._add_chat_message("system", "AI not configured. Please set up your API key in Settings.")
                return False
        p, s = self.settings.provider, self.settings
        missing = {
            'ollama': (not s.ollama_url, "Ollama URL not configured. Please configure in Settings."),
            'gemini': (not s.gemini_api_key, "Gemini API key not configured. Please add in Settings."),
            'cli': (not s.cli_command, "CLI command not configured. Please add a CLI command in Settings."),
            'deepseek': (not s.deepseek_api_key, "DeepSeek API key not configured. Please add in Settings."),
        }
        if p in ('agy', 'antigravity'):
            return True
        if p in missing:
            bad, msg = missing[p]
        else:
            bad, msg = (not s.api_key), "API key not configured. Please add your API key in Settings."
        if bad:
            self._add_chat_message("system", msg)
            return False
        return True

    def _snapshot_generation_params(self) -> Dict[str, Any]:
        """Snapshot client, credentials, model, and generation parameters on the main thread."""
        s = self.settings
        provider = s.provider
        active_model = (s.agy_model or s.model) if provider in ('agy', 'antigravity') else s.model
        client = self.llm_client
        if client is not None:
            if provider == 'gemini':
                client.api_key = s.gemini_api_key
            elif provider == 'anthropic':
                client.api_key = s.api_key
            elif provider == 'deepseek':
                client.api_key = s.deepseek_api_key
            elif provider in ('agy', 'antigravity') and isinstance(client, AgyClient):
                client.model = active_model
                client.effort = s.agy_effort or 'low'
                client.cli_command = s.agy_path or find_antigravity_cli_command()
        return {
            'client': client,
            'provider': provider,
            'model': active_model,
            'system_prompt': s.system_prompt,
            'max_tokens': s.max_tokens,
            'temperature': s.temperature,
            'top_p': s.top_p,
            'top_k': s.top_k,
        }

    def _send_message(self):
        """Send message to AI"""
        if self.is_generating or self._editing:
            return

        message = self.input_text.get(1.0, tk.END).strip()
        if not message and not self.attached_files:
            return
        if not self._provider_ready():
            return

        attachments = list(self.attached_files)
        self.input_text.delete(1.0, tk.END)
        self._update_hint()
        self._auto_resize_input()
        self.attached_files.clear()
        self._update_attachments_display()
        self.refresh_context_summary()

        self._dispatch_message(message, attachments=attachments)

    def _dispatch_message(
        self,
        message: str,
        images: Optional[List[str]] = None,
        attachments: Optional[List[Dict]] = None,
    ):
        """Dispatch a user prompt (and optional images/attachments) to the LLM worker thread."""
        if self.is_generating or self._editing:
            return

        # Immediate debounce and state lock
        self.is_generating = True
        self._gen_id += 1
        gen_id = self._gen_id
        self._cancel = threading.Event()
        cancel = self._cancel
        self._gen_doc_id = self.current_document_id
        self._gen_branch_id = self._active_branch_id
        self._gen_visible = True
        self._gen_t0 = time.time()
        self._spin = 0
        self._set_generating_ui(True)

        try:
            # Build display message (include attachment info)
            display_msg = message
            if attachments:
                names = ', '.join(f['name'] for f in attachments)
                display_msg = f"{message}\n\U0001f4ce Attached: {names}" if message else f"\U0001f4ce Attached: {names}"
            elif not display_msg and images:
                display_msg = f"\U0001f4ce Attached {len(images)} image(s)"

            # History for the API is captured BEFORE the new message is added
            messages = self._history_for_api() if self.include_history_var.get() else []

            # Build current message content & images
            content_parts: List[str] = []
            msg_images: List[str] = list(images) if images is not None else []
            if self.include_doc_var.get() and self.get_document_content:
                doc_content = self.get_document_content()
                if doc_content:
                    content_parts.append(f"[Current Document]\n{doc_content}\n[End Document]\n\n")
            if images is None and self.get_document_images and self.include_doc_var.get():
                for img_data in self.get_document_images()[:3]:  # Limit to 3 images
                    try:
                        img = img_data.get('image')
                        if img and PIL_AVAILABLE:
                            encoded = self.llm_client.encode_image_for_api(img, self.settings.image_max_size[0])
                            if encoded:
                                msg_images.append(encoded)
                    except Exception:
                        pass
            if attachments:
                for attachment in attachments:
                    if attachment['type'] == 'image':
                        msg_images.append(attachment['content'])
                    elif attachment['type'] == 'text':
                        content_parts.append(
                            f"\n[Attached File: {attachment['name']}]\n{attachment['content']}\n[End File]\n")

            # Show + store the user message
            self._remove_empty_state()
            user_msg = ChatMessage(role="user", content=message, images=list(msg_images))
            self._messages.append(user_msg)
            self._draw_message("user", display_msg, user_msg.timestamp, len(self._messages) - 1)
            if self._gen_doc_id:
                self.history_manager.add_message(
                    user_msg, self._gen_doc_id, branch_id=self._gen_branch_id
                )

            content_parts.append(message)
            messages.append({"role": "user", "content": "".join(content_parts)})

            # Assistant card with live progress indicator
            self._start_assistant_stream()

            gen_params = self._snapshot_generation_params()
            thread = threading.Thread(
                target=self._generate_response,
                args=(messages, msg_images, gen_id, cancel, gen_params),
                daemon=True,
            )
            thread.start()
        except Exception as e:
            self._reset_generating_state()
            self.status_label.config(text="Error")
            self._add_chat_message("system", f"Error: failed to dispatch message: {e}")

    def _generate_response(self, messages: List[Dict], images: List[str], gen_id: int,
                           cancel: threading.Event, gen_params: Optional[Dict[str, Any]] = None):
        """Generate response in background thread"""
        try:
            params = gen_params if gen_params is not None else self._snapshot_generation_params()
            client = params['client']
            active_model = params['model']

            text = ""
            stream_kwargs: Dict[str, Any] = {
                'system_prompt': params['system_prompt'],
                'max_tokens': params['max_tokens'],
                'temperature': params['temperature'],
                'top_p': params['top_p'],
                'top_k': params['top_k'],
                'images': images if images else None,
                'model': active_model,
            }
            if isinstance(client, (AgyClient, CliClient)):
                stream_kwargs['cancel_event'] = cancel

            gen = client.send_message_stream(messages, **stream_kwargs)
            try:
                for chunk in gen:
                    if cancel.is_set():
                        break
                    if not chunk:
                        continue
                    text += chunk
                    self.response_queue.put(('chunk', gen_id, chunk))
            finally:
                close = getattr(gen, 'close', None)
                if close:
                    try:
                        close()
                    except Exception:
                        pass
            if not cancel.is_set():
                self.response_queue.put(('done', gen_id, text))
        except Exception as e:
            import traceback
            print(f"[ERROR] _generate_response: {e}\n{traceback.format_exc()}")
            if not cancel.is_set():
                self.response_queue.put(('error', gen_id, str(e)))

    def _process_queue(self):
        """Process response queue (runs on main thread). Chunks are coalesced per tick."""
        try:
            chunks: List[str] = []
            terminal = None
            while True:
                kind, gid, payload = self.response_queue.get_nowait()
                if gid != self._gen_id:
                    continue                       # stale (stopped / superseded)
                if kind == 'chunk':
                    chunks.append(payload)
                else:
                    terminal = (kind, payload)
                    break
        except queue.Empty:
            pass
        except Exception as e:
            print(f"[ERROR] _process_queue: {e}")
            chunks, terminal = [], None
        try:
            if chunks:
                self._on_chunk(''.join(chunks))
            if terminal:
                kind, payload = terminal
                if kind == 'done':
                    self._on_done()
                elif kind == 'error':
                    self._on_error(payload)
        except Exception as e:
            import traceback
            print(f"[ERROR] chat UI update: {e}\n{traceback.format_exc()}")
            self._reset_generating_state()
        self.after(50, self._process_queue)

    # ----------------------------------------------------- generation UI state

    def _set_generating_ui(self, on: bool):
        if on:
            self.send_btn.configure(text="Stop", command=self._stop_generation)
            self.progress.pack(fill=tk.X, padx=8, pady=(4, 0), before=self.options_frame)
            self.progress.start(12)
            self.edit_btn.configure(state=tk.DISABLED)
            self.clear_btn.configure(state=tk.DISABLED)
            if hasattr(self, 'send_btn_tip') and self.send_btn_tip: self.send_btn_tip.set_text("Stop generating AI response and return to ready state.")
            self._tick()
        else:
            self.send_btn.configure(text="Send", command=self._send_message, state=tk.NORMAL)
            if hasattr(self, 'send_btn_tip') and self.send_btn_tip:
                self.send_btn_tip.set_text("Submit your prompt message to the AI assistant (Shift+Enter or Ctrl+Enter). Click while generating to stop.")
            self.progress.stop()
            self.progress.pack_forget()
            self.edit_btn.configure(state=tk.NORMAL)
            self.clear_btn.configure(state=tk.NORMAL)
            if self._tick_id:
                self.after_cancel(self._tick_id)
                self._tick_id = None

    def _reset_generating_state(self):
        self.is_generating = False
        self._pending_active = False
        self._set_generating_ui(False)

    def _pending_text(self, frame: str, elapsed: int) -> str:
        if self.settings.provider in ('agy', 'antigravity', 'cli'):
            return f"{frame} Waiting for the CLI\u2026 {elapsed}s (this can take a while)"
        return f"{frame} Thinking\u2026 {elapsed}s"

    def _tick(self):
        """Animate spinner + elapsed time while a reply is pending (100 ms cadence)."""
        self._tick_id = None
        if not self.is_generating:
            return
        elapsed = int(time.time() - self._gen_t0)
        frame = _SPINNER_FRAMES[self._spin % len(_SPINNER_FRAMES)]
        self._spin += 1
        self.status_label.config(text=f"{frame} Generating\u2026 {elapsed}s")
        if self._pending_active and self._gen_visible and self._active_branch_id == self._gen_branch_id:
            w = self.chat_display
            try:
                with self._writable():
                    w.delete('pending_start', 'end-1c')
                    w.insert(tk.END, self._pending_text(frame, elapsed), ('body', 'pending'))
            except tk.TclError:
                self._pending_active = False
        self._tick_id = self.after(100, self._tick)

    def _start_assistant_stream(self):
        """Create the assistant card (header + animated pending line) and reset stream state."""
        self._stream_msg = ChatMessage(role="assistant", content="")
        self._messages.append(self._stream_msg)
        idx = len(self._messages) - 1
        self._stream_buf = ''
        self._stream_text = ''
        self._stream_state = {'in_code': False, 'table': []}
        w = self.chat_display
        with self._writable():
            w.mark_set('msg_start', 'end-1c')
            w.mark_gravity('msg_start', tk.LEFT)
        self._draw_header("assistant", self._stream_msg.timestamp, idx)
        with self._writable():
            w.mark_set('body_start', 'end-1c')
            w.mark_gravity('body_start', tk.LEFT)
            w.mark_set('pending_start', 'end-1c')
            w.mark_gravity('pending_start', tk.LEFT)
            w.mark_set('tail_start', 'end-1c')
            w.mark_gravity('tail_start', tk.LEFT)
            w.insert(tk.END, self._pending_text(_SPINNER_FRAMES[0], 0), ('body', 'pending'))
        self._pending_active = True
        w.see(tk.END)

    def _clear_pending(self):
        if self._pending_active:
            self._pending_active = False
            with self._writable() as w:
                w.delete('pending_start', 'end-1c')

    def _reattach_stream_card_if_needed(self):
        """Re-render the active streaming card when switching back to its doc/branch mid-generation."""
        if not (self.is_generating and self._gen_visible and self._stream_msg is not None):
            return
        self._remove_empty_state()
        if self._stream_msg not in self._messages:
            self._messages.append(self._stream_msg)
        idx = self._messages.index(self._stream_msg)
        w = self.chat_display
        with self._writable():
            w.mark_set('msg_start', 'end-1c')
            w.mark_gravity('msg_start', tk.LEFT)
        self._draw_header("assistant", self._stream_msg.timestamp, idx)
        with self._writable():
            w.mark_set('body_start', 'end-1c')
            w.mark_gravity('body_start', tk.LEFT)
            w.mark_set('pending_start', 'end-1c')
            w.mark_gravity('pending_start', tk.LEFT)
            w.mark_set('tail_start', 'end-1c')
            w.mark_gravity('tail_start', tk.LEFT)
        if self._stream_text:
            self._pending_active = False
            parts = self._stream_text.split('\n')
            self._stream_buf = parts[-1]
            self._stream_state = {'in_code': False, 'table': []}
            with self._writable():
                for ln in parts[:-1]:
                    self._render_line(ln, self._stream_state, buffer_tables=False)
                w.mark_set('tail_start', 'end-1c')
                if self._stream_buf:
                    w.insert(tk.END, self._stream_buf, ('body', 'md_tail'))
        else:
            self._pending_active = True
            elapsed = int(time.time() - self._gen_t0)
            frame = _SPINNER_FRAMES[self._spin % len(_SPINNER_FRAMES)]
            with self._writable():
                w.insert(tk.END, self._pending_text(frame, elapsed), ('body', 'pending'))
        w.see(tk.END)

    def _on_chunk(self, text: str):
        """Render newly received text: complete lines as markdown, unfinished tail raw."""
        self._stream_text += text
        if self._stream_msg is not None:
            self._stream_msg.content = self._stream_text
        if not (self._gen_visible and self._active_branch_id == self._gen_branch_id):
            return
        w = self.chat_display
        at_bottom = w.yview()[1] >= 0.98
        self._stream_buf += text
        parts = self._stream_buf.split('\n')
        self._stream_buf = parts[-1]
        complete = parts[:-1]
        self._clear_pending()
        with self._writable():
            w.delete('tail_start', 'end-1c')
            for ln in complete:
                self._render_line(ln, self._stream_state, buffer_tables=False)
            w.mark_set('tail_start', 'end-1c')
            if self._stream_buf:
                w.insert(tk.END, self._stream_buf, ('body', 'md_tail'))
        if at_bottom:
            w.see(tk.END)

    def _finalize_stream(self, stopped: bool = False):
        """Flush the unfinished tail as markdown and persist the reply."""
        msg = self._stream_msg
        text = self._stream_text
        w = self.chat_display
        visible_here = self._gen_visible and self._active_branch_id == self._gen_branch_id
        if visible_here:
            self._clear_pending()
            has_table = bool(re.search(r'^\s*\|.*\|\s*$\n\s*\|?\s*:?-{2,}', text, re.MULTILINE))
            if not text.strip():
                # Nothing was produced: drop the empty card
                with self._writable():
                    w.delete('msg_start', 'end-1c')
                if msg in self._messages:
                    self._messages.remove(msg)
            elif has_table:
                with self._writable():
                    w.delete('body_start', 'end-1c')
                self._render_markdown(text, buffer_tables=True)
            else:
                with self._writable():
                    w.delete('tail_start', 'end-1c')
                    if self._stream_buf:
                        self._render_line(self._stream_buf, self._stream_state, buffer_tables=False)
                    self._flush_table(self._stream_state)
        if msg is not None and text.strip():
            msg.content = text
            if visible_here and msg in self._messages:
                msg_idx = self._messages.index(msg)
                with self._writable():
                    w.tag_add(f'msg_card_{msg_idx}', 'msg_start', 'end-1c')
            if self._gen_doc_id:
                self.history_manager.add_message(
                    msg, self._gen_doc_id, branch_id=self._gen_branch_id
                )
        self._stream_msg = None
        self._stream_buf = ''

    def _after_generation(self, status: str):
        was_visible = self._gen_visible
        gen_doc_id = self._gen_doc_id
        gen_branch_id = self._gen_branch_id
        self._reset_generating_state()
        self.status_label.config(text=status)
        if (
            not was_visible
            and self.current_document_id
            and self.current_document_id == gen_doc_id
            and self._active_branch_id == gen_branch_id
        ):
            # User switched away and back mid-generation: reload to show the reply
            self._messages = list(
                self.history_manager.get_history(self.current_document_id, branch_id=self._active_branch_id)
            )
            self._render_all()
        elif was_visible and self.current_document_id == gen_doc_id and self._active_branch_id == gen_branch_id:
            self.chat_display.see(tk.END)
            if status == "Ready":
                self._show_apply_button()
                if TTS_AVAILABLE and REVERB_TTS_AVAILABLE and get_tts_manager:
                    mgr = get_tts_manager()
                    if getattr(mgr.settings, "auto_read_ai_replies", False):
                        last_ai = next(
                            ((i, m) for i, m in enumerate(reversed(self._messages)) if m.role == 'assistant' and m.content.strip()),
                            None,
                        )
                        if last_ai is not None:
                            real_idx = len(self._messages) - 1 - last_ai[0]
                            mgr.speak(last_ai[1].content, clean_markdown=True, tag=f"chat_msg_{real_idx}")
        self.refresh_context_summary()
        self._gen_visible = False

    def _on_done(self):
        self._finalize_stream()
        self._after_generation("Ready")

    def _on_error(self, message: str):
        self._finalize_stream(stopped=True)
        if self._gen_visible:
            self._add_chat_message("system", f"Error: {message}")
        self._after_generation("Error")

    def _stop_generation(self):
        """Stop button: keep whatever has been generated so far."""
        if not self.is_generating:
            return
        self._cancel.set()
        self._gen_id += 1                      # invalidate late results from the worker
        if isinstance(self.llm_client, CliClient):
            client = self.llm_client
            threading.Thread(target=client.close_session, daemon=True).start()
        self._finalize_stream(stopped=True)
        self._after_generation("Stopped")

    # ------------------------------------------------------- insert at cursor

    def _insert_text_at_cursor(self, text: str) -> bool:
        """Insert text into the active editor or spreadsheet cell via callback."""
        if not self.insert_at_cursor_callback or not text or not text.strip():
            return False
        try:
            res = self.insert_at_cursor_callback(text)
            if res is False:
                return False
            self._flash_status("Inserted at cursor")
            return True
        except Exception as e:
            self._flash_status(f"Insert failed: {e}")
            return False

    def _insert_message_at_cursor(self, idx: int):
        """Insert the full content of message idx at the active document cursor."""
        if idx is None or idx < 0 or idx >= len(self._messages):
            return
        self._insert_text_at_cursor(self._messages[idx].content)

    def _insert_selection_at_cursor(self):
        """Insert currently selected text in chat_display at the active document cursor."""
        w = self.chat_display
        if w.tag_ranges(tk.SEL):
            sel = w.get(tk.SEL_FIRST, tk.SEL_LAST)
            self._insert_text_at_cursor(sel)

    # ---------------------------------------------------- context & tokens

    def _schedule_context_refresh(self, delay_ms: int = 120):
        """Debounced refresh of the live context summary and token meter."""
        if self._context_refresh_id:
            try:
                self.after_cancel(self._context_refresh_id)
            except Exception:
                pass
            self._context_refresh_id = None
        try:
            self._context_refresh_id = self.after(delay_ms, self.refresh_context_summary)
        except Exception:
            pass

    def estimate_context_tokens(self) -> Dict[str, Any]:
        """Estimate token usage across system prompt, doc, history, selection, attachments, images, and draft."""
        def _tok(s: Optional[str]) -> int:
            return (len(s) + 3) // 4 if s else 0

        system_tokens = _tok(getattr(self.settings, 'system_prompt', '') or '')

        include_doc = bool(self.include_doc_var.get()) if hasattr(self, 'include_doc_var') else False
        doc_tokens = 0
        doc_images_count = 0
        if include_doc:
            if self.get_document_content:
                try:
                    doc_tokens = _tok(self.get_document_content() or '')
                except Exception:
                    doc_tokens = 0
            if self.get_document_images:
                try:
                    doc_imgs = self.get_document_images() or []
                    doc_images_count = min(3, len(doc_imgs))
                except Exception:
                    doc_images_count = 0

        include_hist = bool(self.include_history_var.get()) if hasattr(self, 'include_history_var') else False
        history_used = 0
        history_tokens = 0
        if include_hist:
            hist_msgs = self._history_for_api()
            history_used = len(hist_msgs)
            history_tokens = sum(_tok(m.get('content', '')) for m in hist_msgs)

        sel_text = (self.pending_selection or {}).get('text', '') if self.pending_selection else ''
        selection_tokens = _tok(sel_text)

        attachment_tokens = 0
        attachment_files = 0
        attachment_images = 0
        for att in self.attached_files:
            if att.get('type') == 'image':
                attachment_images += 1
            else:
                attachment_files += 1
                attachment_tokens += _tok(att.get('content', ''))

        total_images = doc_images_count + attachment_images
        image_tokens = total_images * 258

        draft_text = ''
        if hasattr(self, 'input_text'):
            try:
                draft_text = self.input_text.get('1.0', 'end-1c')
            except Exception:
                draft_text = ''
        draft_tokens = _tok(draft_text)

        total_tokens = (
            system_tokens
            + doc_tokens
            + history_tokens
            + selection_tokens
            + attachment_tokens
            + image_tokens
            + draft_tokens
        )
        return {
            'system_tokens': system_tokens,
            'doc_tokens': doc_tokens,
            'doc_images': doc_images_count,
            'history_tokens': history_tokens,
            'history_used': history_used,
            'history_limit': getattr(self.settings, 'history_limit', 0),
            'selection_tokens': selection_tokens,
            'attachment_tokens': attachment_tokens,
            'attachment_files': attachment_files,
            'attachment_images': attachment_images,
            'total_images': total_images,
            'image_tokens': image_tokens,
            'draft_tokens': draft_tokens,
            'total_tokens': total_tokens,
            'include_doc': include_doc,
            'include_history': include_hist,
        }

    def refresh_context_summary(self):
        """Update the 1-line context summary, token meter color, and breakdown tooltip."""
        self._context_refresh_id = None
        if not hasattr(self, 'context_summary_label') or not hasattr(self, 'token_meter_label'):
            return
        est = self.estimate_context_tokens()

        parts: List[str] = []
        if est['include_doc']:
            parts.append('Doc')
        if est['include_history'] and est['history_used'] > 0:
            n_msg = est['history_used']
            parts.append(f"{n_msg} msg" + ("s" if n_msg != 1 else ""))
        n_att = est['attachment_files'] + est['attachment_images']
        if n_att > 0:
            parts.append(f"{n_att} file" + ("s" if n_att != 1 else ""))
        if est['selection_tokens'] > 0:
            parts.append('Sel')
        summary_text = f"Context: {' + '.join(parts)}" if parts else "Context: Prompt only"

        tok = est['total_tokens']
        tok_str = f"~{tok} tok" if tok < 1000 else f"~{tok / 1000:.1f}k tok"
        if tok >= 100000:
            color = self._pal['err']
            prefix = "\u26a0 "
        elif tok >= 32000:
            color = '#f59e0b' if self._pal.get('dark') else '#d97706'
            prefix = "\u26a0 "
        else:
            color = self._pal['muted']
            prefix = ""

        try:
            self.context_summary_label.config(text=summary_text)
            self.token_meter_label.config(text=f"{prefix}{tok_str}", fg=color)
        except tk.TclError:
            return

        limit_val = est['history_limit']
        limit_lbl = 'All' if limit_val <= 0 else str(limit_val)
        lines = [
            f"System prompt/harness: ~{est['system_tokens']:,} tok",
            f"Document/Sheet: ~{est['doc_tokens']:,} tok" + ("" if est['include_doc'] else " (off)"),
            f"History ({est['history_used']}/{limit_lbl} msgs): ~{est['history_tokens']:,} tok"
            + ("" if est['include_history'] else " (off)"),
            f"Selection: ~{est['selection_tokens']:,} tok",
            f"Attachments ({est['attachment_files']} text): ~{est['attachment_tokens']:,} tok",
            f"Images ({est['total_images']} total): ~{est['image_tokens']:,} tok",
            f"Draft prompt: ~{est['draft_tokens']:,} tok",
            f"Estimated Total: ~{tok:,} tok",
        ]
        tip_text = "\n".join(lines)
        for tip_attr in ('context_tooltip', 'context_summary_tooltip', 'token_meter_tooltip'):
            tip = getattr(self, tip_attr, None)
            if tip:
                tip.set_text(tip_text)

    # ---------------------------------------------------------- attachments

    @staticmethod
    def _format_bytes(num_bytes: int) -> str:
        if num_bytes < 1024:
            return f"{max(0, int(num_bytes))} B"
        if num_bytes < 1024 * 1024:
            return f"{max(1, round(num_bytes / 1024))} KB"
        return f"{num_bytes / (1024 * 1024):.1f} MB"

    def _build_pil_thumbnail(self, pil_img) -> Optional[Any]:
        """Build a 20x20 ImageTk.PhotoImage thumbnail safely (returns None in headless Tk)."""
        if not PIL_AVAILABLE or ImageTk is None or pil_img is None:
            return None
        try:
            thumb = pil_img.copy()
            if thumb.mode not in ('RGB', 'RGBA'):
                thumb = thumb.convert('RGB')
            thumb.thumbnail((20, 20), Image.Resampling.LANCZOS)
            return ImageTk.PhotoImage(thumb, master=self)
        except Exception:
            return None

    def _attach_pil_image(self, img, name: str = "clipboard.png",
                          source_path: Optional[str] = None) -> bool:
        """Encode a PIL Image and stage it as a normalized image attachment."""
        if not PIL_AVAILABLE or img is None:
            messagebox.showwarning("Warning", "PIL not available. Cannot attach images.", parent=self)
            return False
        try:
            from io import BytesIO
            orig_dims = (int(img.size[0]), int(img.size[1]))
            work = img.copy()
            thumb_img = self._build_pil_thumbnail(work)
            if work.mode != 'RGB':
                work = work.convert('RGB')
            max_size = self.settings.image_max_size
            if work.size[0] > max_size[0] or work.size[1] > max_size[1]:
                work.thumbnail(max_size, Image.Resampling.LANCZOS)
            buffer = BytesIO()
            work.save(buffer, format='JPEG', quality=85)
            raw_jpg = buffer.getvalue()
            encoded = base64.b64encode(raw_jpg).decode('utf-8')
            raw_bytes = os.path.getsize(source_path) if (source_path and os.path.isfile(source_path)) else len(raw_jpg)
            ext = Path(source_path).suffix.lower() if source_path else (Path(name).suffix.lower() or '.png')
            self.attached_files.append({
                'id': uuid.uuid4().hex[:10],
                'path': source_path,
                'name': name,
                'type': 'image',
                'content': encoded,
                'raw_bytes': raw_bytes,
                'ext': ext,
                'dims': orig_dims,
                'thumb_img': thumb_img,
            })
            self._update_attachments_display()
            self._schedule_context_refresh(10)
            self.status_label.config(text=f"Attached: {name}")
            return True
        except Exception as e:
            messagebox.showerror("Error", f"Failed to attach image: {e}", parent=self)
            return False

    def _attach_from_path(self, file_path: str) -> bool:
        """Stage an image, office/PDF document (via MarkItDown), or text/code file from disk."""
        if not file_path or not os.path.isfile(file_path):
            return False
        p = Path(file_path)
        file_name = p.name
        file_ext = p.suffix.lower()
        image_extensions = {'.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp'}
        doc_extensions = {'.pdf', '.docx', '.pptx', '.xlsx', '.xls', '.epub'}

        try:
            if file_ext in image_extensions:
                if not PIL_AVAILABLE or Image is None:
                    messagebox.showwarning("Warning", "PIL not available. Cannot attach images.", parent=self)
                    return False
                with Image.open(file_path) as img:
                    img.load()
                    return self._attach_pil_image(img, name=file_name, source_path=str(file_path))

            raw_bytes = p.stat().st_size
            if file_ext in doc_extensions:
                try:
                    from markitdown import MarkItDown
                except ImportError:
                    messagebox.showwarning(
                        "Warning",
                        f"MarkItDown is required to extract text from {file_ext} files.",
                        parent=self,
                    )
                    return False
                try:
                    md = MarkItDown()
                    res = md.convert(str(file_path))
                    content = getattr(res, 'text_content', None)
                    if content is None:
                        content = str(res or '')
                except Exception as e:
                    messagebox.showwarning(
                        "Warning",
                        f"Could not extract text from '{file_name}': {e}",
                        parent=self,
                    )
                    return False
                if not content.strip():
                    messagebox.showwarning(
                        "Warning",
                        f"No extractable text found in '{file_name}'.",
                        parent=self,
                    )
                    return False
            else:
                with open(file_path, 'rb') as f:
                    raw = f.read()
                if b'\x00' in raw[:8192]:
                    messagebox.showwarning(
                        "Warning",
                        "Cannot read file. It may be binary or use an unsupported encoding.",
                        parent=self,
                    )
                    return False
                try:
                    content = raw.decode('utf-8')
                except UnicodeDecodeError:
                    content = raw.decode('latin-1')

            if len(content) > 50000:
                content = content[:50000] + "\n... [truncated]"

            self.attached_files.append({
                'id': uuid.uuid4().hex[:10],
                'path': str(file_path),
                'name': file_name,
                'type': 'text',
                'content': content,
                'raw_bytes': raw_bytes,
                'ext': file_ext,
                'dims': None,
                'thumb_img': None,
            })
            self._update_attachments_display()
            self._schedule_context_refresh(10)
            self.status_label.config(text=f"Attached: {file_name}")
            return True
        except Exception as e:
            messagebox.showerror("Error", f"Failed to attach file: {e}", parent=self)
            return False

    def _attach_file(self):
        """Open multi-select file dialog to attach images, documents, or text/code files."""
        filetypes = [
            (
                "All supported",
                "*.png *.jpg *.jpeg *.gif *.bmp *.webp "
                "*.pdf *.docx *.pptx *.xlsx *.xls *.epub "
                "*.txt *.md *.py *.json *.xml *.csv *.html *.css *.js",
            ),
            ("Images", "*.png *.jpg *.jpeg *.gif *.bmp *.webp"),
            ("Documents", "*.pdf *.docx *.pptx *.xlsx *.xls *.epub"),
            ("Text & Code files", "*.txt *.md *.py *.json *.xml *.csv *.html *.css *.js"),
            ("All files", "*.*"),
        ]

        file_paths = filedialog.askopenfilenames(
            title="Attach File(s)",
            filetypes=filetypes,
            parent=self.winfo_toplevel(),
        )
        if not file_paths:
            return
        for fp in file_paths:
            self._attach_from_path(fp)

    def _on_input_paste(self, event=None):
        """Intercept Ctrl+V to attach clipboard images or file paths when present."""
        if PIL_AVAILABLE and ImageGrab is not None:
            try:
                clip = ImageGrab.grabclipboard()
            except Exception:
                clip = None
            if Image is not None and isinstance(clip, Image.Image):
                ts = datetime.now().strftime("%H%M%S")
                self._attach_pil_image(clip, name=f"clipboard_{ts}.png")
                return 'break'
            if isinstance(clip, (list, tuple)):
                attached_any = False
                for item in clip:
                    if isinstance(item, str) and os.path.isfile(item):
                        if self._attach_from_path(item):
                            attached_any = True
                if attached_any:
                    return 'break'
        self.after_idle(self._auto_resize_input)
        self.after_idle(self._update_hint)
        self._schedule_context_refresh(10)
        return None

    def _update_attachments_display(self):
        """Render staged attachments as wrapping pill badges, or collapse to 0px when empty."""
        for child in list(self.attachments_pill_container.winfo_children()):
            child.destroy()
        self._attachment_thumbs.clear()
        self.attachments_label.config(text="")
        self.attachments_label.pack_forget()

        if not self.attached_files:
            if self.attachments_frame.winfo_manager():
                self.attachments_frame.pack_forget()
            self._schedule_context_refresh(10)
            return

        if not self.attachments_frame.winfo_manager():
            self.attachments_frame.pack(fill=tk.X, padx=8, pady=(0, 2), before=self.input_resize_grip)

        avail_w = max(240, self.attachments_frame.winfo_width() or self.winfo_width() or 270)
        row = self._reg(tk.Frame(self.attachments_pill_container), bg='panel')
        row.pack(fill=tk.X, pady=1)
        row_w = 0
        row_count = 0

        for idx, att in enumerate(self.attached_files):
            name = att.get('name', 'attachment')
            short_name = name if len(name) <= 18 else name[:15] + "\u2026"
            is_img = att.get('type') == 'image'
            ext = (att.get('ext') or Path(name).suffix or '').lstrip('.').upper()
            dims = att.get('dims')
            raw_bytes = att.get('raw_bytes', len(att.get('content', '')))
            meta = f"{dims[0]}x{dims[1]}" if (is_img and dims) else self._format_bytes(raw_bytes)
            label_text = f"{short_name} ({meta})"

            est_w = 48 + len(label_text) * 6 + 24
            if row_count > 0 and (row_w + est_w > avail_w - 16 or (avail_w < 360 and row_count >= 2)):
                row = self._reg(tk.Frame(self.attachments_pill_container), bg='panel')
                row.pack(fill=tk.X, pady=1)
                row_w = 0
                row_count = 0

            pill = self._reg(
                tk.Frame(row, highlightthickness=1, bd=0, cursor='hand2'),
                bg='hdr_user_bg', highlightbackground='border',
            )
            pill.pack(side=tk.LEFT, padx=(0, 4), pady=1)

            thumb = att.get('thumb_img')
            if is_img and thumb is not None:
                self._attachment_thumbs.append(thumb)
                icon_lbl = self._reg(
                    tk.Label(pill, image=thumb, bd=0, cursor='hand2'),
                    bg='hdr_user_bg',
                )
                icon_lbl.pack(side=tk.LEFT, padx=(4, 3), pady=2)
            else:
                badge_txt = "[IMG]" if is_img else (f"[{ext[:4]}]" if ext else "\U0001f4c4")
                icon_lbl = self._reg(
                    tk.Label(pill, text=badge_txt, font=(SANS_FONT, 7, 'bold'), cursor='hand2'),
                    bg='hdr_user_bg', fg='accent',
                )
                icon_lbl.pack(side=tk.LEFT, padx=(5, 2), pady=2)

            txt_lbl = self._reg(
                tk.Label(pill, text=label_text, font=(SANS_FONT, 8), cursor='hand2'),
                bg='hdr_user_bg', fg='text',
            )
            txt_lbl.pack(side=tk.LEFT, padx=(0, 3), pady=2)

            rm_btn = self._reg(
                tk.Button(
                    pill, text="\u2715", relief=tk.FLAT, bd=0, cursor='hand2', takefocus=0,
                    font=(SANS_FONT, 8), padx=3, pady=0,
                    command=lambda i=idx: self._remove_attachment(i),
                ),
                bg='hdr_user_bg', fg='muted', activebackground='hdr_user_bg', activeforeground='err',
            )
            rm_btn.pack(side=tk.LEFT, padx=(0, 3), pady=1)

            tip_parts = [name, f"Type: {att.get('type', 'file')} {('.' + ext.lower()) if ext else ''}".strip()]
            tip_parts.append(f"Size: {self._format_bytes(raw_bytes)}")
            if dims:
                tip_parts.append(f"Dimensions: {dims[0]}x{dims[1]}")
            if att.get('path'):
                tip_parts.append(f"Path: {att['path']}")
            tip_parts.append("Click to preview")
            tip_str = "\n".join(tip_parts)
            for w_part in (pill, icon_lbl, txt_lbl):
                w_part.bind('<Button-1>', lambda _e, i=idx: self._preview_attachment(i))
                ToolTip(w_part, tip_str)
            ToolTip(rm_btn, f"Remove {name}")

            row_w += est_w
            row_count += 1

        clear_btn = self._reg(
            tk.Button(
                row, text="Clear all", relief=tk.FLAT, bd=0, cursor='hand2', takefocus=0,
                font=(SANS_FONT, 8), padx=5, pady=1, command=self._clear_attachments,
            ),
            bg='panel', fg='muted', activebackground='panel', activeforeground='err',
        )
        clear_btn.pack(side=tk.LEFT, padx=(2, 0), pady=1)
        ToolTip(clear_btn, "Remove all staged attachments")
        self._schedule_context_refresh(10)

    def _remove_attachment(self, idx: int):
        """Remove a single staged attachment by index."""
        if 0 <= idx < len(self.attached_files):
            removed = self.attached_files.pop(idx)
            self._update_attachments_display()
            self.refresh_context_summary()
            self._flash_status(f"Removed attachment: {removed.get('name', '')}")

    def _clear_attachments(self):
        """Remove all staged attachments."""
        if self.attached_files:
            self.attached_files.clear()
            self._update_attachments_display()
            self.refresh_context_summary()
            self.status_label.config(text="Attachments cleared")

    def _on_attachments_click(self, event=None):
        """Legacy handler preserved for compatibility."""
        if self.attached_files:
            if messagebox.askyesno("Clear Attachments", "Remove all attached files?", parent=self):
                self._clear_attachments()

    def _preview_attachment(self, idx: int):
        """Open a clean modal/toplevel preview popup for an attached image or document/text."""
        if idx < 0 or idx >= len(self.attached_files):
            return
        att = self.attached_files[idx]
        P = self._pal
        top = tk.Toplevel(self.winfo_toplevel())
        top.title(f"Attachment Preview \u2014 {att.get('name', 'File')}")
        top.configure(bg=P['panel'])
        top.transient(self.winfo_toplevel())

        hdr = tk.Frame(top, bg=P['panel'])
        hdr.pack(fill=tk.X, padx=10, pady=(10, 6))
        tk.Label(
            hdr, text=att.get('name', 'Attachment'),
            font=(SANS_FONT, 10, 'bold'), bg=P['panel'], fg=P['text'], anchor=tk.W,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        meta_parts = []
        if att.get('dims'):
            meta_parts.append(f"{att['dims'][0]}x{att['dims'][1]}")
        if att.get('raw_bytes') is not None:
            meta_parts.append(self._format_bytes(att['raw_bytes']))
        if att.get('path'):
            meta_parts.append(att['path'])
        if meta_parts:
            tk.Label(
                top, text=" \u2022 ".join(meta_parts),
                font=(SANS_FONT, 8), bg=P['panel'], fg=P['muted'], anchor=tk.W, wraplength=540,
            ).pack(fill=tk.X, padx=10, pady=(0, 6))

        if att.get('type') == 'image' and PIL_AVAILABLE and Image is not None and ImageTk is not None:
            try:
                from io import BytesIO
                src_path = att.get('path')
                if src_path and os.path.isfile(src_path):
                    pil_img = Image.open(src_path)
                else:
                    pil_img = Image.open(BytesIO(base64.b64decode(att['content'])))
                with pil_img:
                    disp = pil_img.copy()
                    if disp.mode not in ('RGB', 'RGBA'):
                        disp = disp.convert('RGB')
                    disp.thumbnail((560, 440), Image.Resampling.LANCZOS)
                    photo = ImageTk.PhotoImage(disp, master=top)
                top._preview_photo = photo
                lbl = tk.Label(top, image=photo, bg=P['display_bg'], bd=1, relief=tk.SOLID)
                lbl.pack(padx=10, pady=4)
            except Exception as e:
                tk.Label(
                    top, text=f"Unable to render image preview: {e}",
                    font=(SANS_FONT, 9), bg=P['panel'], fg=P['err'],
                ).pack(padx=10, pady=12)
        else:
            txt = scrolledtext.ScrolledText(
                top, width=70, height=22, wrap=tk.WORD,
                bg=P['display_bg'], fg=P['text'], font=(MONO_FONT, 9),
                relief=tk.FLAT, highlightthickness=1, highlightbackground=P['border'],
            )
            txt.pack(fill=tk.BOTH, expand=True, padx=10, pady=4)
            txt.insert('1.0', att.get('content', ''))
            txt.configure(state=tk.DISABLED)

        btn_row = tk.Frame(top, bg=P['panel'])
        btn_row.pack(fill=tk.X, padx=10, pady=(6, 10))
        tk.Button(
            btn_row, text="Close", command=top.destroy, relief=tk.FLAT, bd=0,
            cursor='hand2', font=(SANS_FONT, 9), padx=12, pady=4,
            bg=P['btn_bg'], fg=P['btn_fg'], activebackground=P['btn_hover'],
        ).pack(side=tk.RIGHT)
        top.bind('<Escape>', lambda _e: top.destroy())

    # ------------------------------------------------------------ Branching

    def _refresh_branch_bar(self):
        """Show branch bar only when the active document has more than 1 branch."""
        if not hasattr(self, 'branch_bar'):
            return
        if self.current_document_id:
            active_id, branches = self.history_manager.list_branches(self.current_document_id)
            self._active_branch_id = active_id
        else:
            branches = []

        if len(branches) > 1:
            self._branch_id_map = {}
            seen_names: Dict[str, int] = {}
            for b in branches:
                seen_names[b['name']] = seen_names.get(b['name'], 0) + 1
            values = []
            active_label = None
            for b in branches:
                base = b['name']
                label = f"{base} ({b['id'][2:6]})" if seen_names[base] > 1 else base
                self._branch_id_map[label] = b['id']
                values.append(label)
                if b['id'] == self._active_branch_id:
                    active_label = label
            self.branch_combo['values'] = values
            if active_label:
                self.branch_var.set(active_label)
            if not self.branch_bar.winfo_manager():
                self.branch_bar.pack(fill=tk.X, padx=8, pady=(0, 4), before=self.display_container)
        else:
            self._branch_id_map = {}
            if self.branch_bar.winfo_manager():
                self.branch_bar.pack_forget()

    def _on_branch_combo_select(self, event=None):
        label = self.branch_var.get()
        target_id = self._branch_id_map.get(label)
        if target_id and target_id != self._active_branch_id:
            self._switch_branch(target_id)

    def _switch_branch(self, target_id: str):
        """Switch the active conversation branch for the current document."""
        if not target_id:
            return
        self.commit_edit_mode()
        if self.is_generating:
            self._gen_visible = bool(
                target_id == self._gen_branch_id and self.current_document_id == self._gen_doc_id
            )
        if self.current_document_id:
            self._messages = list(
                self.history_manager.switch_branch(target_id, self.current_document_id)
            )
            self._active_branch_id = self.history_manager.get_active_branch_id(self.current_document_id)
        else:
            self._active_branch_id = target_id
        self._render_all()
        if self.is_generating and self._gen_visible:
            self._reattach_stream_card_if_needed()
        self._refresh_branch_bar()
        self.refresh_context_summary()

    def _rename_active_branch(self):
        """Prompt to rename the active conversation branch."""
        if not self.current_document_id:
            return
        _, branches = self.history_manager.list_branches(self.current_document_id)
        cur_name = next((b['name'] for b in branches if b['id'] == self._active_branch_id), '')
        new_name = simpledialog.askstring(
            "Rename Branch", "Enter branch name:",
            initialvalue=cur_name, parent=self.winfo_toplevel(),
        )
        if new_name and new_name.strip():
            if self.history_manager.rename_branch(
                self._active_branch_id, new_name.strip(), self.current_document_id
            ):
                self._refresh_branch_bar()
                self._flash_status(f"Branch renamed to {new_name.strip()}")

    def _delete_active_branch(self):
        """Delete the active branch (unless it is the last branch) and switch cleanly."""
        if not self.current_document_id:
            return
        if self.is_generating and self._gen_branch_id == self._active_branch_id:
            self._flash_status("Wait for generation to finish (or press Stop) before deleting active branch")
            return
        _, branches = self.history_manager.list_branches(self.current_document_id)
        if len(branches) <= 1:
            return
        if not messagebox.askyesno(
            "Delete Branch", "Delete the current branch and switch to another?", parent=self
        ):
            return
        new_active = self.history_manager.delete_branch(
            self._active_branch_id, self.current_document_id
        )
        if new_active:
            self._active_branch_id = new_active
            self._messages = list(
                self.history_manager.get_history(self.current_document_id, branch_id=new_active)
            )
            if self.is_generating:
                self._gen_visible = bool(
                    self._active_branch_id == self._gen_branch_id
                    and self.current_document_id == self._gen_doc_id
                )
            self._render_all()
            if self.is_generating and self._gen_visible:
                self._reattach_stream_card_if_needed()
            self._refresh_branch_bar()
            self.refresh_context_summary()
            self._flash_status("Branch deleted")

    def _fork_from_message(
        self,
        idx: int,
        new_prompt: str,
        branch_name: Optional[str] = None,
        auto_send: bool = True,
    ) -> Optional[str]:
        """Non-destructively fork a new branch at idx (resolving assistant -> preceding user) and optionally send."""
        if idx is None or idx < 0 or idx >= len(self._messages):
            return None
        if self.is_generating:
            self._flash_status("Wait for generation to finish (or press Stop) before forking")
            return None
        if self._editing:
            self._exit_edit_mode(save=False)

        target_role = self._messages[idx].role
        user_idx: Optional[int] = None
        if target_role == 'user':
            user_idx = idx
        else:
            for k in range(idx - 1, -1, -1):
                if self._messages[k].role == 'user':
                    user_idx = k
                    break
        if user_idx is None:
            user_idx = idx

        orig_msg = self._messages[user_idx] if 0 <= user_idx < len(self._messages) else None
        orig_images = (
            list(getattr(orig_msg, 'images', None) or [])
            if (orig_msg is not None and orig_msg.role == 'user')
            else []
        )

        if self.current_document_id:
            new_branch_id = self.history_manager.create_fork(
                user_idx,
                branch_name=branch_name,
                source_branch_id=self._active_branch_id,
                source_messages=self._messages,
                document_path=self.current_document_id,
            )
        else:
            new_branch_id = f"b_{uuid.uuid4().hex[:8]}"

        self._active_branch_id = new_branch_id
        self._messages = list(self._messages[:user_idx])
        self._refresh_branch_bar()
        self._render_all()

        prompt_clean = (new_prompt or "").strip()
        if auto_send and prompt_clean:
            if self._provider_ready():
                self._dispatch_message(prompt_clean, images=orig_images)
        elif prompt_clean:
            self.input_text.delete('1.0', tk.END)
            self.input_text.insert('1.0', prompt_clean)
            self._update_hint()
            self._auto_resize_input()
            self._schedule_context_refresh(10)
            self.input_text.focus_set()

        return new_branch_id

    def _open_fork_dialog(self, idx: int):
        """Open modal dialog to edit prompt & fork a new conversation branch from turn idx."""
        if idx is None or idx < 0 or idx >= len(self._messages):
            return
        if self.is_generating:
            self._flash_status("Wait for generation to finish (or press Stop) before forking")
            return
        if self._editing:
            self._exit_edit_mode(save=False)

        user_idx: Optional[int] = None
        if self._messages[idx].role == 'user':
            user_idx = idx
        else:
            for k in range(idx - 1, -1, -1):
                if self._messages[k].role == 'user':
                    user_idx = k
                    break
        initial_prompt = self._messages[user_idx].content if user_idx is not None else ""

        P = self._pal
        top = tk.Toplevel(self.winfo_toplevel())
        top.title("Edit & Fork Conversation Branch")
        top.configure(bg=P['panel'])
        top.transient(self.winfo_toplevel())
        top.grab_set()

        tk.Label(
            top, text="Branch name (optional):", font=(SANS_FONT, 9),
            bg=P['panel'], fg=P['text'], anchor=tk.W,
        ).pack(fill=tk.X, padx=12, pady=(10, 2))
        name_var = tk.StringVar(value="")
        name_entry = tk.Entry(
            top, textvariable=name_var, font=(SANS_FONT, 9),
            bg=P['input_bg'], fg=P['input_fg'], insertbackground=P['input_fg'],
            relief=tk.FLAT, highlightthickness=1, highlightbackground=P['border'],
        )
        name_entry.pack(fill=tk.X, padx=12, pady=(0, 8))

        tk.Label(
            top, text="Edited prompt for the new branch:", font=(SANS_FONT, 9),
            bg=P['panel'], fg=P['text'], anchor=tk.W,
        ).pack(fill=tk.X, padx=12, pady=(0, 2))
        prompt_box = scrolledtext.ScrolledText(
            top, width=56, height=8, wrap=tk.WORD, font=(SANS_FONT, 9),
            bg=P['input_bg'], fg=P['input_fg'], insertbackground=P['input_fg'],
            relief=tk.FLAT, highlightthickness=1, highlightbackground=P['border'],
        )
        prompt_box.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 8))
        prompt_box.insert('1.0', initial_prompt)
        prompt_box.focus_set()

        auto_var = tk.BooleanVar(value=True)
        tk.Checkbutton(
            top, text="Send immediately on fork", variable=auto_var,
            font=(SANS_FONT, 9), bg=P['panel'], fg=P['text'],
            activebackground=P['panel'], activeforeground=P['text'],
            selectcolor=P['input_bg'], anchor=tk.W, bd=0, highlightthickness=0,
        ).pack(fill=tk.X, padx=12, pady=(0, 8))

        btn_row = tk.Frame(top, bg=P['panel'])
        btn_row.pack(fill=tk.X, padx=12, pady=(0, 12))

        def _confirm(_event=None):
            new_prompt = prompt_box.get('1.0', 'end-1c')
            bname = name_var.get().strip() or None
            send_now = bool(auto_var.get())
            top.destroy()
            self._fork_from_message(idx, new_prompt, branch_name=bname, auto_send=send_now)
            return 'break'

        tk.Button(
            btn_row, text="Cancel", command=top.destroy, relief=tk.FLAT, bd=0,
            cursor='hand2', font=(SANS_FONT, 9), padx=10, pady=4,
            bg=P['btn_bg'], fg=P['btn_fg'], activebackground=P['btn_hover'],
        ).pack(side=tk.RIGHT, padx=(6, 0))
        tk.Button(
            btn_row, text="Fork Branch", command=_confirm, relief=tk.FLAT, bd=0,
            cursor='hand2', font=(SANS_FONT, 9), padx=12, pady=4,
            bg=P['accent'], fg=P['accent_fg'], activebackground=P['accent_hover'],
        ).pack(side=tk.RIGHT)

        prompt_box.bind('<Control-Return>', _confirm)
        prompt_box.bind('<Shift-Return>', _confirm)
        top.bind('<Escape>', lambda _e: top.destroy())

    # ------------------------------------------------------------ Edit Chat

    def _update_edit_banner(self):
        limit = self.settings.history_limit
        sent = "all messages are" if limit <= 0 else f"only the last {limit} messages are"
        self.edit_banner_label.config(
            text=("Editing raw markdown. Messages are separated by lines like \u2500\u2500\u2500\u2500 [user] "
                  f"\u2500\u2500\u2500\u2500 or [assistant]; {sent} sent to the model."))

    def _on_edit_toggle(self):
        if self.edit_var.get():
            self._enter_edit_mode()
        else:
            self._exit_edit_mode(save=True)

    def _enter_edit_mode(self):
        if self.is_generating:
            self.edit_var.set(False)
            self._flash_status("Wait for the reply (or press Stop) before editing")
            return
        self._editing = True
        self._edit_original = serialize_history(self._messages)
        self.edit_text.delete('1.0', tk.END)
        self.edit_text.insert('1.0', self._edit_original)
        self.edit_text.edit_reset()
        self.chat_display.pack_forget()
        self._update_edit_banner()
        self.edit_banner.pack(fill=tk.X, pady=(0, 4))
        self.edit_text.pack(fill=tk.BOTH, expand=True)
        for btn in (self.send_btn, self.attach_btn, self.clear_btn):
            btn.configure(state=tk.DISABLED)
        self.edit_text.focus_set()
        self.status_label.config(text="Editing chat history")

    def _exit_edit_mode(self, save: bool = True):
        if not self._editing:
            return
        self._editing = False
        self.edit_var.set(False)
        new_text = self.edit_text.get('1.0', 'end-1c')
        self.edit_text.pack_forget()
        self.edit_banner.pack_forget()
        self.chat_display.pack(fill=tk.BOTH, expand=True)
        for btn in (self.send_btn, self.attach_btn, self.clear_btn):
            btn.configure(state=tk.NORMAL)
        status = "Ready"
        if save and new_text.strip() != self._edit_original.strip():
            new_msgs = parse_history(new_text, self._messages)
            old_keys = [(m.role, m.content) for m in self._messages]
            if [(m.role, m.content) for m in new_msgs] != old_keys:
                self._messages = new_msgs
                if self.current_document_id:
                    self.history_manager.save_history(
                        new_msgs, self.current_document_id, branch_id=self._active_branch_id
                    )
                status = "Chat history updated"
        self._render_all()
        self.status_label.config(text=status)

    def _discard_edit_mode(self):
        self._exit_edit_mode(save=False)

    def commit_edit_mode(self):
        """Save and leave Edit Chat mode if it is active (document switch, sidebar hide, exit)."""
        if self._editing:
            self._exit_edit_mode(save=True)

    # ------------------------------------------------------------- history

    def _clear_history(self):
        """Clear chat history for current document"""
        if self.is_generating:
            self._flash_status("Wait for the reply (or press Stop) first")
            return
        if self.current_document_id:
            if messagebox.askyesno("Clear History", "Clear chat history for this document?", parent=self):
                self.history_manager.clear_history(self.current_document_id)
                self._active_branch_id = 'b_main'
                self._messages = []
                self._refresh_branch_bar()
                self._render_all()
                self.status_label.config(text="History cleared")
        else:
            self._active_branch_id = 'b_main'
            self._messages = []
            self._refresh_branch_bar()
            self._render_all()

    def _open_settings(self, initial_tab: int = 0):
        """Open settings dialog"""
        AISettingsDialog(self.winfo_toplevel(), self.settings, on_save=self._on_settings_saved, initial_tab=initial_tab)

    def _on_quick_harness_select(self, event=None):
        """Activate selected reusable instruction harness directly from the chat sidebar."""
        name = self.harness_quick_var.get()
        if self.settings.select_harness(name) is not None:
            self.refresh_context_summary()
            self._flash_status(f"Harness active: {name}")

    def _on_settings_saved(self):
        """Called when settings are saved"""
        self._init_llm_client()
        self._update_badge()
        if self._editing:
            self._update_edit_banner()
        self.history_limit_var.set(self._limit_to_text(self.settings.history_limit))
        if hasattr(self, 'harness_quick_cb'):
            self.harness_quick_cb['values'] = self.settings.get_harness_names()
            self.harness_quick_var.set(self.settings.active_harness)
        self.refresh_context_summary()
        self.status_label.config(text="Settings saved")

    def set_document_id(self, doc_id: Optional[str]):
        """Set current document ID and load its chat history"""
        if doc_id == self.current_document_id:
            return  # Same document, keep current chat display
        self.commit_edit_mode()
        self.current_document_id = doc_id
        if doc_id:
            self._active_branch_id = self.history_manager.get_active_branch_id(doc_id)
            self._messages = list(
                self.history_manager.get_history(doc_id, branch_id=self._active_branch_id)
            )
        else:
            self._active_branch_id = 'b_main'
            self._messages = []
        if self.is_generating:
            self._gen_visible = bool(
                doc_id == self._gen_doc_id and self._active_branch_id == self._gen_branch_id
            )
        self._refresh_branch_bar()
        self._render_all()
        if self.is_generating and self._gen_visible:
            self._reattach_stream_card_if_needed()
        self.refresh_context_summary()

    def reload_settings(self):
        """Reload settings (e.g., after settings dialog)"""
        self.settings = get_ai_settings()
        self._init_llm_client()
        self._update_badge()
        self.history_limit_var.set(self._limit_to_text(self.settings.history_limit))
        if hasattr(self, 'harness_quick_cb'):
            self.harness_quick_cb['values'] = self.settings.get_harness_names()
            self.harness_quick_var.set(self.settings.active_harness)
        self.refresh_context_summary()

    # === Transfer to Chat / Selection Methods ===

    def set_pending_selection(self, text: str, start_index: str, end_index: str):
        """Set a pending selection from the editor for 'Transfer to Chat'"""
        self.pending_selection = {
            'text': text,
            'start_index': start_index,
            'end_index': end_index,
        }
        # Determine location display (Spreadsheet cell/range vs Document lines)
        if text.startswith("[Spreadsheet Range:"):
            m = re.search(r"\[Spreadsheet Range:\s*([^\]]+)\]", text)
            rng_name = m.group(1) if m else "Range"
            loc = f"Range {rng_name}"
        elif re.match(r"^[A-Za-z]+[0-9]+$", str(start_index)) and re.match(r"^[A-Za-z]+[0-9]+$", str(end_index)):
            if start_index == end_index:
                loc = f"Cell {start_index}"
            else:
                loc = f"Range {start_index}:{end_index}"
        else:
            try:
                start_line = start_index.split('.')[0]
                end_line = end_index.split('.')[0]
                if start_line == end_line:
                    loc = f"line {start_line}"
                else:
                    loc = f"lines {start_line}\u2013{end_line}"
            except Exception:
                loc = "selection"
        preview = text[:60].replace('\n', ' ')
        if len(text) > 60:
            preview += '\u2026'
        self.selection_indicator_label.config(text=f"\U0001f4cc Selection ({loc}): {preview}")
        self.selection_indicator_frame.pack(fill=tk.X, padx=8, pady=(0, 3), before=self.status_label)
        # Pre-fill input with quoted selection
        self.input_text.delete('1.0', tk.END)
        quoted = '\n'.join(f'> {l}' for l in text.split('\n'))
        self.input_text.insert('1.0', quoted + '\n\n')
        self.input_text.mark_set(tk.INSERT, tk.END)
        self.input_text.focus_set()
        self._update_hint()
        self._auto_resize_input()
        self.refresh_context_summary()

    def _clear_pending_selection(self):
        """Clear pending selection state"""
        self.pending_selection = None
        self.selection_indicator_frame.pack_forget()
        self._remove_apply_buttons()
        self.refresh_context_summary()

    def _review_and_apply_message(self, idx: int):
        """Open DiffPanel to review and selectively apply any assistant message to the document."""
        if not self.apply_edit_callback or idx is None or idx < 0 or idx >= len(self._messages):
            return
        msg = self._messages[idx]
        if not msg.content or not msg.content.strip():
            return
        self._apply_response_to_document(msg.content.strip(), self.pending_selection)

    def _show_apply_button(self):
        """Show an 'Apply to Document' button below the last AI message in the chat"""
        if not self.apply_edit_callback:
            return
        last = next((m for m in reversed(self._messages) if m.role == 'assistant'), None)
        if last is None or not last.content.strip():
            return
        response_text = last.content.strip()
        sel = self.pending_selection

        notepad = self.winfo_toplevel()
        cur_tab = getattr(notepad, 'current_tab', None)
        is_sheet = bool(cur_tab and getattr(cur_tab, 'tab_type', 'document') == 'spreadsheet')

        has_sheet_patches = False
        if is_sheet:
            has_sheet_patches = bool(
                re.search(r"```(?:spreadsheet-edits|spreadsheet|excel|csv|tsv)", response_text, re.IGNORECASE) or
                re.search(r"\b[A-Za-z]{1,3}[1-9][0-9]*\s*[:=]\s*", response_text) or
                ("|" in response_text and "\n|" in response_text)
            )

        if not sel and not has_sheet_patches:
            return

        btn_text = "\u2714 Review & Apply to Spreadsheet" if is_sheet else "\u2714 Review & Apply to Document"

        w = self.chat_display
        with self._writable():
            w.insert(tk.END, '\n', ('body',))
            apply_btn = ttk.Button(
                w, text=btn_text,
                command=lambda: self._apply_response_to_document(response_text, sel))
            w.window_create(tk.END, window=apply_btn, padx=12)
            w.insert(tk.END, '  ', ('body',))

            def _on_discard():
                self._clear_pending_selection()
                try:
                    apply_btn.destroy()
                    discard_btn.destroy()
                except Exception:
                    pass

            discard_btn = ttk.Button(w, text="\u2718 Discard", command=_on_discard)
            w.window_create(tk.END, window=discard_btn)
            w.insert(tk.END, '\n', ('body',))
        w.see(tk.END)

    def _apply_response_to_document(self, response_text: str, selection: Optional[Dict] = None):
        """Open the diff panel to apply AI response to document"""
        if not self.apply_edit_callback:
            return
        orig = selection['text'] if selection else None
        start_idx = selection['start_index'] if selection else None
        end_idx = selection['end_index'] if selection else None

        def _on_applied(*_args, **_kwargs):
            self._clear_pending_selection()

        accepts_cb = False
        kw_name: Optional[str] = None
        accepts_var_kw = False
        try:
            sig = inspect.signature(self.apply_edit_callback)
            params = list(sig.parameters.values())
            pos_params = [
                p for p in params
                if p.kind in (inspect.Parameter.POSITIONAL_ONLY, inspect.Parameter.POSITIONAL_OR_KEYWORD)
            ]
            accepts_cb = (
                len(pos_params) >= 5
                or any(p.kind == inspect.Parameter.VAR_POSITIONAL for p in params)
            )
            for p in params:
                if p.kind == inspect.Parameter.KEYWORD_ONLY and p.name in (
                    'on_applied', 'on_confirm', 'on_complete', 'on_accept', 'callback'
                ):
                    kw_name = p.name
                    break
            accepts_var_kw = any(p.kind == inspect.Parameter.VAR_KEYWORD for p in params)
        except (ValueError, TypeError):
            pass

        if accepts_cb:
            self.apply_edit_callback(orig, response_text, start_idx, end_idx, _on_applied)
        elif kw_name:
            self.apply_edit_callback(orig, response_text, start_idx, end_idx, **{kw_name: _on_applied})
        elif accepts_var_kw:
            self.apply_edit_callback(orig, response_text, start_idx, end_idx, on_applied=_on_applied)
        else:
            self.apply_edit_callback(orig, response_text, start_idx, end_idx)

    def _remove_apply_buttons(self):
        """Remove any embedded Apply/Discard buttons from chat display"""
        # The buttons are embedded windows referencing the old selection; they are
        # dropped on the next redraw. Clearing pending selection is sufficient.
        pass

