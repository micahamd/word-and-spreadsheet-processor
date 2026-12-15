"""
Spreadsheet Tab and Engine for MarkItDown Notepad

Provides an Excel-like interactive spreadsheet processor with virtualized 2D grid,
safe AST formula engine (SUM, AVERAGE, ROUND, MIN, MAX, COUNT, IF, etc.),
bidirectional AI Chat integration, and Excel/TSV/CSV/Markdown table interoperability.
"""

import ast
import bisect
import calendar
import csv
import datetime
import decimal
import io
import json
import math
import os
import re
from typing import Dict, List, Tuple, Any, Optional, Set, Union, Callable
try:
    import tkinter as tk
    from tkinter import ttk, messagebox, filedialog, colorchooser
    import tkinter.font as tkfont
    TKINTER_AVAILABLE = True
except ImportError:
    tk = None
    ttk = None
    messagebox = None
    filedialog = None
    colorchooser = None
    tkfont = None
    TKINTER_AVAILABLE = False

_TK_TOPLEVEL_BASE = tk.Toplevel if TKINTER_AVAILABLE else object
_TK_CANVAS_BASE = tk.Canvas if TKINTER_AVAILABLE else object
_TK_TEXT_BASE = tk.Text if TKINTER_AVAILABLE else object
_TK_FRAME_BASE = ttk.Frame if TKINTER_AVAILABLE else object

try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font as OpenpyxlFont, Alignment as OpenpyxlAlignment
    OPENPYXL_AVAILABLE = True
except ImportError:
    openpyxl = None  # type: ignore
    PatternFill = OpenpyxlFont = OpenpyxlAlignment = None  # type: ignore
    OPENPYXL_AVAILABLE = False


# =============================================================================
# Blank Sentinel, Range & Style Structures, Color Palettes
# =============================================================================

class _BlankCell:
    """Sentinel representing an empty/unpopulated spreadsheet cell during formula evaluation."""

    def __bool__(self) -> bool:
        return False

    def __str__(self) -> str:
        return ""

    def __repr__(self) -> str:
        return "<BLANK>"


_BLANK = _BlankCell()


def _normalize_hex_color(val: Optional[str]) -> Optional[str]:
    """Validate and normalize '#rgb' or '#rrggbb' hex strings to lowercase '#rrggbb'."""
    if not val or not isinstance(val, str):
        return None
    s = val.strip()
    if not s.startswith("#"):
        return None
    body = s[1:]
    if len(body) == 3 and re.fullmatch(r"[0-9a-fA-F]{3}", body):
        body = "".join(ch * 2 for ch in body)
    if len(body) == 6 and re.fullmatch(r"[0-9a-fA-F]{6}", body):
        return f"#{body.lower()}"
    return None


def _blend_hex_colors(hex_a: str, hex_b: str, weight_a: float = 0.72) -> str:
    """Blend two '#rrggbb' colors cleanly for semi-transparent selection tint over cell fill."""
    na = _normalize_hex_color(hex_a) or "#ffffff"
    nb = _normalize_hex_color(hex_b) or "#ede9fe"
    try:
        ra, ga, ba = int(na[1:3], 16), int(na[3:5], 16), int(na[5:7], 16)
        rb, gb, bb = int(nb[1:3], 16), int(nb[3:5], 16), int(nb[5:7], 16)
        w = max(0.0, min(1.0, float(weight_a)))
        r = int(round(ra * w + rb * (1.0 - w)))
        g = int(round(ga * w + gb * (1.0 - w)))
        b = int(round(ba * w + bb * (1.0 - w)))
        return f"#{max(0, min(255, r)):02x}{max(0, min(255, g)):02x}{max(0, min(255, b)):02x}"
    except Exception:
        return nb


CELL_FILL_PALETTE: List[Tuple[str, str]] = [
    ("White", "#ffffff"), ("Soft Gray", "#e2e8f0"), ("Warm Cream", "#fef9c3"), ("Soft Yellow", "#fef08a"),
    ("Amber Tint", "#fde68a"), ("Peach", "#fed7aa"), ("Rose Tint", "#fecdd3"), ("Soft Coral", "#fca5a5"),
    ("Soft Green", "#bbf7d0"), ("Mint", "#99f6e4"), ("Soft Blue", "#bfdbfe"), ("Lavender", "#ddd6fe"),
    ("Gold", "#fde047"), ("Orange", "#fdba74"), ("Crimson", "#ef4444"), ("Emerald", "#86efac"),
    ("Sky Blue", "#93c5fd"), ("Violet", "#c4b5fd"), ("Teal", "#5eead4"), ("Slate", "#cbd5e1"),
    ("Navy Header", "#1e3a8a"), ("Royal Purple", "#4c1d95"), ("Forest Green", "#14532d"), ("Charcoal", "#334155"),
]

CELL_FONT_PALETTE: List[Tuple[str, str]] = [
    ("Black", "#000000"), ("Charcoal", "#334155"), ("Slate Gray", "#64748b"), ("White", "#ffffff"),
    ("Crimson Red", "#dc2626"), ("Dark Red", "#991b1b"), ("Burnt Orange", "#ea580c"), ("Amber", "#d97706"),
    ("Forest Green", "#16a34a"), ("Emerald", "#059669"), ("Teal", "#0d9488"), ("Royal Blue", "#2563eb"),
    ("Navy", "#1e3a8a"), ("Indigo", "#4f46e5"), ("Violet", "#7c3aed"), ("Magenta", "#c026d3"),
    ("Rose", "#e11d48"), ("Deep Brown", "#78350f"), ("Olive", "#4d7c0f"), ("Cyan", "#0284c7"),
]


class _ColorPalettePopup(_TK_TOPLEVEL_BASE):
    """Lightweight Excel-style swatch grid popup for cell Fill/Highlight or Font color."""

    def __init__(
        self,
        anchor_widget: "tk.Widget",
        palette: List[Tuple[str, str]],
        reset_label: str,
        on_select: Callable[[Optional[str]], None],
    ):
        super().__init__(anchor_widget)
        self.on_select = on_select
        self.wm_overrideredirect(True)
        self.configure(bg="#ffffff", relief=tk.SOLID, borderwidth=1)

        container = tk.Frame(self, bg="#ffffff", padx=8, pady=8)
        container.pack(fill=tk.BOTH, expand=True)

        reset_btn = tk.Button(
            container,
            text=reset_label,
            command=lambda: self._pick(None),
            relief=tk.FLAT,
            bg="#f8fafc",
            fg="#1e293b",
            activebackground="#ede9fe",
            font=("Segoe UI", 9),
            pady=3,
            cursor="hand2",
        )
        reset_btn.pack(fill=tk.X, pady=(0, 6))

        grid_frame = tk.Frame(container, bg="#ffffff")
        grid_frame.pack()
        cols = 6 if len(palette) >= 24 else 5
        for idx, (cname, chex) in enumerate(palette):
            r, c = divmod(idx, cols)
            sw = tk.Button(
                grid_frame,
                text="",
                width=2,
                height=1,
                bg=chex,
                activebackground=chex,
                relief=tk.SOLID,
                bd=1,
                cursor="hand2",
                command=lambda h=chex: self._pick(h),
            )
            sw.grid(row=r, column=c, padx=2, pady=2)
            ToolTip(sw, f"{cname} ({chex})")

        more_btn = tk.Button(
            container,
            text="More Colors...",
            command=self._choose_custom,
            relief=tk.FLAT,
            bg="#f3effa",
            fg="#4c1d95",
            activebackground="#ede9fe",
            font=("Segoe UI", 9, "bold"),
            pady=3,
            cursor="hand2",
        )
        more_btn.pack(fill=tk.X, pady=(6, 0))

        self.update_idletasks()
        try:
            ax = anchor_widget.winfo_rootx()
            ay = anchor_widget.winfo_rooty() + anchor_widget.winfo_height() + 2
            pw, ph = self.winfo_reqwidth(), self.winfo_reqheight()
            sw_px, sh_px = self.winfo_screenwidth(), self.winfo_screenheight()
            if ax + pw > sw_px - 8:
                ax = max(8, sw_px - pw - 8)
            if ay + ph > sh_px - 8:
                ay = max(8, anchor_widget.winfo_rooty() - ph - 2)
            self.wm_geometry(f"+{ax}+{ay}")
        except Exception:
            pass

        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<FocusOut>", self._on_focus_out)
        self.focus_set()

    def _on_focus_out(self, _event=None):
        self.after(60, self._check_focus_close)

    def _check_focus_close(self):
        try:
            if not self.winfo_exists():
                return
            focused = self.focus_get()
            if focused is None or focused.winfo_toplevel() is not self:
                self.destroy()
        except Exception:
            try:
                self.destroy()
            except Exception:
                pass

    def _pick(self, hex_color: Optional[str]):
        try:
            self.destroy()
        finally:
            self.on_select(hex_color)

    def _choose_custom(self):
        try:
            self.withdraw()
            chosen = colorchooser.askcolor(title="Choose Custom Color", parent=self.master)
        finally:
            try:
                self.destroy()
            except Exception:
                pass
        if chosen and chosen[1]:
            self.on_select(_normalize_hex_color(chosen[1]))


class CellRange(list):
    """List subclass preserving 2D matrix structure for VLOOKUP, INDEX, and MATCH."""
    def __init__(self, values: List[Any], r1: int, c1: int, r2: int, c2: int, matrix: List[List[Any]]):
        super().__init__(values)
        self.r1 = r1
        self.c1 = c1
        self.r2 = r2
        self.c2 = c2
        self.matrix = matrix


# =============================================================================
# Coordinate & Reference Utilities
# =============================================================================

def col_index_to_letter(col_idx: int) -> str:
    """Convert a 0-based column index to an Excel column letter (e.g. 0 -> A, 25 -> Z, 26 -> AA)."""
    result = []
    col = col_idx + 1
    while col > 0:
        col, remainder = divmod(col - 1, 26)
        result.append(chr(65 + remainder))
    return "".join(reversed(result))


def col_letter_to_index(col_str: str) -> int:
    """Convert an Excel column letter to a 0-based index (e.g. A -> 0, Z -> 25, AA -> 26)."""
    col_str = col_str.strip().upper()
    idx = 0
    for char in col_str:
        if not ("A" <= char <= "Z"):
            raise ValueError(f"Invalid column character: {char}")
        idx = idx * 26 + (ord(char) - ord("A") + 1)
    return idx - 1


MAX_SHEET_ROWS = 1048576  # 1-based Excel max row (0-based 0..1048575)
MAX_SHEET_COLS = 16384    # Excel max column XFD (0-based 0..16383)

_CELL_REF_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")
_RANGE_REF_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*):\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")


def _is_valid_sheet_coord(row: int, col: int) -> bool:
    return 0 <= row < MAX_SHEET_ROWS and 0 <= col < MAX_SHEET_COLS


def parse_cell_ref(ref_str: str) -> Optional[Tuple[int, int]]:
    """Parse a single cell reference string (e.g. 'A1', '$B$5') into (row, col) 0-based indices."""
    m = _CELL_REF_RE.match(ref_str.strip())
    if not m:
        return None
    col_str, row_str = m.groups()
    try:
        col = col_letter_to_index(col_str)
        row = int(row_str) - 1
        if not _is_valid_sheet_coord(row, col):
            return None
        return (row, col)
    except Exception:
        return None


def cell_to_ref(row: int, col: int) -> str:
    """Convert (row, col) 0-based indices to Excel coordinate (e.g. (0, 0) -> 'A1')."""
    return f"{col_index_to_letter(col)}{row + 1}"


def parse_range_ref(range_str: str) -> Optional[Tuple[Tuple[int, int], Tuple[int, int]]]:
    """Parse a range reference (e.g. 'A1:C5') into ((r1, c1), (r2, c2))."""
    m = _RANGE_REF_RE.match(range_str.strip())
    if not m:
        return None
    c1_str, r1_str, c2_str, r2_str = m.groups()
    try:
        c1 = col_letter_to_index(c1_str)
        r1 = int(r1_str) - 1
        c2 = col_letter_to_index(c2_str)
        r2 = int(r2_str) - 1
        if not (_is_valid_sheet_coord(r1, c1) and _is_valid_sheet_coord(r2, c2)):
            return None
        return ((min(r1, r2), min(c1, c2)), (max(r1, r2), max(c1, c2)))
    except Exception:
        return None


def expand_range(r1: int, c1: int, r2: int, c2: int) -> List[Tuple[int, int]]:
    """Return all (row, col) coordinates within the bounding box."""
    cells = []
    min_r, max_r = min(r1, r2), max(r1, r2)
    min_c, max_c = min(c1, c2), max(c1, c2)
    for r in range(min_r, max_r + 1):
        for c in range(min_c, max_c + 1):
            cells.append((r, c))
    return cells


def _transform_outside_strings(formula: str, pattern: re.Pattern, repl_fn: Callable) -> str:
    """Apply regex substitution only outside single/double-quoted string literals."""
    parts = []
    last_end = 0
    for m in re.finditer(r'("(?:""|[^"])*"|\'(?:\'\'|[^\'])*\')', formula):
        chunk = formula[last_end:m.start()]
        parts.append(pattern.sub(repl_fn, chunk))
        parts.append(m.group(0))
        last_end = m.end()
    parts.append(pattern.sub(repl_fn, formula[last_end:]))
    return "".join(parts)


def shift_formula_references(formula: str, dr: int, dc: int) -> str:
    """Shift relative cell/column/row coordinates in an Excel formula by (dr, dc), preserving $ locks."""
    if not formula or not formula.startswith("="):
        return formula

    def _repl(m):
        try:
            if m.group(2) is not None:
                ac1, c1, ac2, c2 = m.group(1), m.group(2), m.group(3), m.group(4)
                i1 = col_letter_to_index(c1)
                i2 = col_letter_to_index(c2)
                if not (0 <= i1 < MAX_SHEET_COLS and 0 <= i2 < MAX_SHEET_COLS):
                    return m.group(0)
                ni1 = i1 if ac1 else max(0, min(MAX_SHEET_COLS - 1, i1 + dc))
                ni2 = i2 if ac2 else max(0, min(MAX_SHEET_COLS - 1, i2 + dc))
                s1 = f"${col_index_to_letter(ni1)}" if ac1 else col_index_to_letter(ni1)
                s2 = f"${col_index_to_letter(ni2)}" if ac2 else col_index_to_letter(ni2)
                return f"{s1}:{s2}"
            if m.group(6) is not None:
                ar1, r1, ar2, r2 = m.group(5), m.group(6), m.group(7), m.group(8)
                row1 = int(r1) - 1
                row2 = int(r2) - 1
                if not (0 <= row1 < MAX_SHEET_ROWS and 0 <= row2 < MAX_SHEET_ROWS):
                    return m.group(0)
                nr1 = row1 if ar1 else max(0, min(MAX_SHEET_ROWS - 1, row1 + dr))
                nr2 = row2 if ar2 else max(0, min(MAX_SHEET_ROWS - 1, row2 + dr))
                s1 = f"${nr1 + 1}" if ar1 else str(nr1 + 1)
                s2 = f"${nr2 + 1}" if ar2 else str(nr2 + 1)
                return f"{s1}:{s2}"
            abs_c, col_str, abs_r, row_str = m.group(9), m.group(10), m.group(11), m.group(12)
            c = col_letter_to_index(col_str)
            r = int(row_str) - 1
            if not _is_valid_sheet_coord(r, c):
                return m.group(0)
            new_c = c if abs_c else max(0, min(MAX_SHEET_COLS - 1, c + dc))
            new_r = r if abs_r else max(0, min(MAX_SHEET_ROWS - 1, r + dr))
            c_str = f"${col_index_to_letter(new_c)}" if abs_c else col_index_to_letter(new_c)
            r_str = f"${new_r + 1}" if abs_r else str(new_r + 1)
            return f"{c_str}{r_str}"
        except Exception:
            return m.group(0)

    pattern = re.compile(
        r'(?<![A-Za-z0-9_])(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_(])'
        r'|(?<![A-Za-z0-9_])(\$?)([1-9][0-9]*):(\$?)([1-9][0-9]*)(?![A-Za-z0-9_(])'
        r'|(?<![A-Za-z0-9_])(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)(?![A-Za-z0-9_(])'
    )
    return _transform_outside_strings(formula, pattern, _repl)


_STRUCTURAL_REF_BODY = (
    r'(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*):(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)(?![A-Za-z0-9_(])'
    r'|(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_(])'
    r'|(\$?)([1-9][0-9]*):(\$?)([1-9][0-9]*)(?![A-Za-z0-9_(])'
    r'|(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)(?![A-Za-z0-9_(])'
)


def _shift_structural_ref_groups(
    groups: Tuple[Optional[str], ...],
    axis: str,
    boundary: int,
    delta: int,
) -> Optional[str]:
    """Shift a 20-group structural reference tuple; return None when invalid/unchanged."""
    def _adj_range_pair(v1: int, v2: int) -> Optional[Tuple[int, int]]:
        lo, hi = min(v1, v2), max(v1, v2)
        if delta > 0:
            n_lo = lo + delta if lo >= boundary else lo
            n_hi = hi + delta if hi >= boundary else hi
        else:
            del_start = boundary
            del_end = boundary + (-delta) - 1
            if lo >= del_start and hi <= del_end:
                return None
            n_lo = lo if lo < del_start else (del_start if lo <= del_end else lo + delta)
            n_hi = hi if hi < del_start else (del_start - 1 if hi <= del_end else hi + delta)
        return (n_lo, n_hi) if v1 <= v2 else (n_hi, n_lo)

    def _adj_single(v: int) -> Optional[int]:
        if delta > 0:
            return v + delta if v >= boundary else v
        del_start = boundary
        del_end = boundary + (-delta) - 1
        if del_start <= v <= del_end:
            return None
        return v + delta if v > del_end else v

    try:
        # 1. Bounded cell range: [$]C1[$]R1:[$]C2[$]R2
        if groups[1] is not None:
            ac1, c1_s, ar1, r1_s, ac2, c2_s, ar2, r2_s = groups[:8]
            c1, r1 = col_letter_to_index(c1_s), int(r1_s) - 1
            c2, r2 = col_letter_to_index(c2_s), int(r2_s) - 1
            if not (_is_valid_sheet_coord(r1, c1) and _is_valid_sheet_coord(r2, c2)):
                return None
            if axis == "row":
                res = _adj_range_pair(r1, r2)
                if res is None:
                    return "#REF!"
                nr1, nr2 = res
                nc1, nc2 = c1, c2
            else:
                res = _adj_range_pair(c1, c2)
                if res is None:
                    return "#REF!"
                nc1, nc2 = res
                nr1, nr2 = r1, r2
            if not (_is_valid_sheet_coord(nr1, nc1) and _is_valid_sheet_coord(nr2, nc2)):
                return "#REF!"
            p1 = f"{'$' if ac1 else ''}{col_index_to_letter(nc1)}{'$' if ar1 else ''}{nr1 + 1}"
            p2 = f"{'$' if ac2 else ''}{col_index_to_letter(nc2)}{'$' if ar2 else ''}{nr2 + 1}"
            return f"{p1}:{p2}"

        # 2. Whole-column range: [$]C1:[$]C2
        if groups[9] is not None:
            ac1, c1_s, ac2, c2_s = groups[8], groups[9], groups[10], groups[11]
            c1, c2 = col_letter_to_index(c1_s), col_letter_to_index(c2_s)
            if not (0 <= c1 < MAX_SHEET_COLS and 0 <= c2 < MAX_SHEET_COLS):
                return None
            if axis != "col":
                return None
            res = _adj_range_pair(c1, c2)
            if res is None:
                return "#REF!"
            nc1, nc2 = res
            if not (0 <= nc1 < MAX_SHEET_COLS and 0 <= nc2 < MAX_SHEET_COLS):
                return "#REF!"
            return f"{'$' if ac1 else ''}{col_index_to_letter(nc1)}:{'$' if ac2 else ''}{col_index_to_letter(nc2)}"

        # 3. Whole-row range: [$]R1:[$]R2
        if groups[13] is not None:
            ar1, r1_s, ar2, r2_s = groups[12], groups[13], groups[14], groups[15]
            r1, r2 = int(r1_s) - 1, int(r2_s) - 1
            if not (0 <= r1 < MAX_SHEET_ROWS and 0 <= r2 < MAX_SHEET_ROWS):
                return None
            if axis != "row":
                return None
            res = _adj_range_pair(r1, r2)
            if res is None:
                return "#REF!"
            nr1, nr2 = res
            if not (0 <= nr1 < MAX_SHEET_ROWS and 0 <= nr2 < MAX_SHEET_ROWS):
                return None
            return f"{'$' if ar1 else ''}{nr1 + 1}:{'$' if ar2 else ''}{nr2 + 1}"

        # 4. Single cell ref: [$]C[$]R
        ac, col_s, ar, row_s = groups[16], groups[17], groups[18], groups[19]
        c, r = col_letter_to_index(col_s), int(row_s) - 1
        if not _is_valid_sheet_coord(r, c):
            return None
        if axis == "row":
            nr = _adj_single(r)
            if nr is None:
                return "#REF!"
            nc = c
        else:
            nc = _adj_single(c)
            if nc is None:
                return "#REF!"
            nr = r
        if not _is_valid_sheet_coord(nr, nc):
            return "#REF!"
        return f"{'$' if ac else ''}{col_index_to_letter(nc)}{'$' if ar else ''}{nr + 1}"
    except Exception:
        return None


def _adjust_formula_for_structural_edit(formula: str, axis: str, boundary: int, delta: int) -> str:
    """Adjust local formula references for row/col insert or delete, skipping sheet-qualified refs."""
    if not formula or not formula.startswith("=") or delta == 0:
        return formula

    def _repl(m):
        shifted = _shift_structural_ref_groups(m.groups(), axis, boundary, delta)
        return shifted if shifted is not None else m.group(0)

    pattern = re.compile(
        r'(?<![A-Za-z0-9_!:])(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*):(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)(?![A-Za-z0-9_(])'
        r'|(?<![A-Za-z0-9_!:])(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_(])'
        r'|(?<![A-Za-z0-9_!:])(\$?)([1-9][0-9]*):(\$?)([1-9][0-9]*)(?![A-Za-z0-9_(])'
        r'|(?<![A-Za-z0-9_!:])(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)(?![A-Za-z0-9_(])'
    )
    return _transform_outside_strings(formula, pattern, _repl)


def adjust_formula_for_other_sheet_edit(
    formula: str, edited_sheet: str, axis: str, boundary: int, delta: int
) -> str:
    """Shift only references prefixed by edited_sheet! or 'edited_sheet'! for cross-sheet structural edits."""
    if not formula or not formula.startswith("=") or delta == 0 or not edited_sheet:
        return formula

    def _repl(m):
        if m.group(1) is not None:
            return m.group(1)
        q = m.group("quoted")
        b = m.group("bare")
        raw_name = q[1:-1].replace("''", "'") if q is not None else b
        if not raw_name or raw_name.casefold() != edited_sheet.casefold():
            return m.group(0)
        prefix = f"{q if q is not None else b}!"
        shifted = _shift_structural_ref_groups(m.groups()[3:], axis, boundary, delta)
        if shifted is None:
            return m.group(0)
        return f"{prefix}{shifted}"

    pattern = re.compile(
        r'("(?:""|[^"])*")'
        r"|(?<![A-Za-z0-9_.\]])(?:(?P<quoted>'(?:''|[^'])+')|(?P<bare>[A-Za-z0-9_.]+))!(?:"
        + _STRUCTURAL_REF_BODY
        + r")"
    )
    return pattern.sub(_repl, formula)


def _skip_excel_quoted_literal(s: str, start: int) -> int:
    """Return index immediately after an Excel doubled-quote string literal starting at start."""
    quote = s[start]
    i = start + 1
    n = len(s)
    while i < n:
        if s[i] == quote:
            if i + 1 < n and s[i + 1] == quote:
                i += 2
                continue
            return i + 1
        i += 1
    return n


def _rewrite_trailing_percents(chunk: str) -> str:
    """Rewrite Excel trailing percentage operators (50%, A1%, (...)%) to (/100)."""
    if "%" not in chunk:
        return chunk
    s = chunk
    i = 0
    num_or_ident_re = re.compile(
        r"(?<![A-Za-z0-9_])(?:[A-Za-z_][A-Za-z0-9_]*|(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)$"
    )
    while i < len(s):
        ch = s[i]
        if ch in ("'", '"'):
            i = _skip_excel_quoted_literal(s, i)
            continue
        if ch == "%":
            start_idx = None
            if i > 0 and s[i - 1] == ")":
                depth = 0
                j = i - 1
                while j >= 0:
                    if s[j] == ")":
                        depth += 1
                    elif s[j] == "(":
                        depth -= 1
                        if depth == 0:
                            start_idx = j
                            break
                    j -= 1
                if start_idx is not None:
                    ident_m = re.search(r"[A-Za-z_][A-Za-z0-9_]*$", s[:start_idx])
                    if ident_m:
                        start_idx = ident_m.start()
            elif i > 0 and (s[i - 1].isalnum() or s[i - 1] == "_"):
                m = num_or_ident_re.search(s[:i])
                if m:
                    start_idx = m.start()
            if start_idx is not None:
                inner = s[start_idx:i]
                replacement = f"({inner}/100)"
                s = s[:start_idx] + replacement + s[i + 1:]
                i = start_idx + len(replacement)
                continue
        i += 1
    return s


def _wrap_unary_minus_before_pow(chunk: str) -> str:
    """Wrap unary minus before '^' so Excel precedence (-2^2 == 4) is preserved."""
    if "-" not in chunk or "^" not in chunk:
        return chunk
    s = chunk
    i = 0
    num_re = re.compile(r"^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?")
    while i < len(s):
        ch = s[i]
        if ch in ("'", '"'):
            i = _skip_excel_quoted_literal(s, i)
            continue
        if ch == "-":
            p = i - 1
            while p >= 0 and s[p].isspace():
                p -= 1
            if p >= 0 and s[p] not in "(,[+-*/^&=<>!":
                i += 1
                continue
            j = i + 1
            while j < len(s) and (s[j].isspace() or s[j] in "+-"):
                j += 1
            if j >= len(s):
                i += 1
                continue
            end_op = None
            if s[j] == "(":
                depth = 0
                k = j
                while k < len(s):
                    if s[k] in ("'", '"'):
                        k = _skip_excel_quoted_literal(s, k)
                        continue
                    elif s[k] == "(":
                        depth += 1
                    elif s[k] == ")":
                        depth -= 1
                        if depth == 0:
                            end_op = k + 1
                            break
                    k += 1
            elif s[j].isalpha() or s[j] == "_":
                k = j + 1
                while k < len(s) and (s[k].isalnum() or s[k] == "_"):
                    k += 1
                k_ws = k
                while k_ws < len(s) and s[k_ws].isspace():
                    k_ws += 1
                if k_ws < len(s) and s[k_ws] == "(":
                    depth = 0
                    m_idx = k_ws
                    while m_idx < len(s):
                        if s[m_idx] in ("'", '"'):
                            m_idx = _skip_excel_quoted_literal(s, m_idx)
                            continue
                        elif s[m_idx] == "(":
                            depth += 1
                        elif s[m_idx] == ")":
                            depth -= 1
                            if depth == 0:
                                end_op = m_idx + 1
                                break
                        m_idx += 1
                else:
                    end_op = k
            elif s[j].isdigit() or s[j] == ".":
                m_num = num_re.match(s[j:])
                if m_num:
                    end_op = j + m_num.end()
            if end_op is not None:
                k = end_op
                while k < len(s) and s[k].isspace():
                    k += 1
                if k < len(s) and s[k] == "^":
                    s = s[:i] + f"({s[i:end_op]})" + s[end_op:]
                    i += 2
                    continue
        i += 1
    return s


_SHEET_TOKEN = re.compile(
    r'"(?:[^"]|"")*"|(?<![\w.\]])(?:'
    r"'(?P<quoted>(?:''|[^'])+)'|(?P<bare>[\w.]+))!"
)


def rename_sheet_refs(raw: str, old: str, new: str) -> str:
    """Rewrite local qualifiers only, skipping quoted strings and external workbooks."""
    if not raw.startswith("="):
        return raw

    def replace(match):
        name = match["quoted"] or match["bare"]
        if name and name.replace("''", "'").casefold() == old.casefold():
            return "'" + new.replace("'", "''") + "'!"
        return match[0]

    return _SHEET_TOKEN.sub(replace, raw)


def preprocess_excel_formula(expr: str) -> str:
    """Transform Excel formula syntax ($A$1, $E:$E, $1:$5, <>, =, ^, %, ranges, cross-sheet refs) to AST-evaluable Python."""
    cleaned = expr.strip()
    if not cleaned:
        return ""

    _ref_body = (
        r"(?:\$?([A-Za-z]{1,3})\$?([1-9][0-9]*):\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)"
        r"|\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})"
        r"|\$?([1-9][0-9]*):\$?([1-9][0-9]*)"
        r"|\$?([A-Za-z]{1,3})\$?([1-9][0-9]*))(?![A-Za-z0-9_(])"
    )
    xsheet_pat = re.compile(
        r'("(?:""|[^"])*")'
        + r"|'((?:''|[^'])+)'!" + _ref_body
        + r"|('(?:\'\'|[^\'])*')"
        + r"|(?<![A-Za-z0-9_'])([A-Za-z_][A-Za-z0-9_.]*)!" + _ref_body
    )

    def _excel_dq(s: str) -> str:
        return '"' + str(s).replace('"', '""') + '"'

    def _format_xsheet(sheet_name: str, offset: int, m: re.Match) -> str:
        s_dq = _excel_dq(sheet_name)
        if m.group(offset) is not None:
            r1 = f"{m.group(offset)}{m.group(offset + 1)}"
            r2 = f"{m.group(offset + 2)}{m.group(offset + 3)}"
            return f'_XSHEET_RANGE_({s_dq}, {_excel_dq(r1)}, {_excel_dq(r2)})'
        if m.group(offset + 4) is not None:
            return f'_XSHEET_COLRANGE_({s_dq}, {_excel_dq(m.group(offset + 4))}, {_excel_dq(m.group(offset + 5))})'
        if m.group(offset + 6) is not None:
            return f'_XSHEET_ROWRANGE_({s_dq}, {int(m.group(offset + 6))}, {int(m.group(offset + 7))})'
        ref = f"{m.group(offset + 8)}{m.group(offset + 9)}"
        return f'_XSHEET_CELL_({s_dq}, {_excel_dq(ref)})'

    def _xsheet_repl(m: re.Match) -> str:
        if m.group(1) is not None:
            return m.group(1)
        if m.group(2) is not None:
            return _format_xsheet(m.group(2).replace("''", "'"), 3, m)
        if m.group(13) is not None:
            return m.group(13)
        return _format_xsheet(m.group(14), 15, m)

    def _process_refs_and_errors(chunk: str) -> str:
        # 0b. Strip _xlfn. / _xlfn._xlws. prefixes on Excel function names
        chunk = re.sub(
            r"(?<![A-Za-z0-9_])_xlfn\.(?:_xlws\.)?(?=[A-Za-z_])",
            "",
            chunk,
            flags=re.IGNORECASE,
        )

        # 1a. Bounded cell ranges $A$1:$B$10 -> _RANGE_('A1', 'B10')
        range_pat = re.compile(r"(?<![A-Za-z0-9_])(\$?[A-Za-z]{1,3}\$?[1-9][0-9]*):(\$?[A-Za-z]{1,3}\$?[1-9][0-9]*)(?![A-Za-z0-9_(])")
        def _range_repl(m):
            c1 = m.group(1).replace('$', '')
            c2 = m.group(2).replace('$', '')
            return f"_RANGE_('{c1}', '{c2}')"
        chunk = range_pat.sub(_range_repl, chunk)

        # 1b. Whole-column ranges $E:$E or D:F -> _COLRANGE_('E', 'E')
        col_range_pat = re.compile(r"(?<![A-Za-z0-9_])\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![A-Za-z0-9_(])")
        chunk = col_range_pat.sub(lambda m: f"_COLRANGE_('{m.group(1)}', '{m.group(2)}')", chunk)

        # 1c. Whole-row ranges $1:$5 or 2:4 -> _ROWRANGE_(1, 5)
        row_range_pat = re.compile(r"(?<![A-Za-z0-9_])\$?([1-9][0-9]*):\$?([1-9][0-9]*)(?![A-Za-z0-9_(])")
        chunk = row_range_pat.sub(lambda m: f"_ROWRANGE_({int(m.group(1))}, {int(m.group(2))})", chunk)

        # 2. Strip $ from remaining single cell references $A$1, A$1, $A1 -> A1
        single_ref_pat = re.compile(r'(?<![A-Za-z0-9_])\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)(?![A-Za-z0-9_(])')
        chunk = single_ref_pat.sub(lambda m: f"{m.group(1)}{m.group(2)}", chunk)

        # 3. Translate #REF! and standard error literals so Python AST doesn't treat '#' as a comment
        chunk = chunk.replace("#REF!", "__EXCEL_REF_ERR__")
        chunk = chunk.replace("#DIV/0!", "__EXCEL_DIV0_ERR__")
        chunk = chunk.replace("#VALUE!", "__EXCEL_VALUE_ERR__")
        chunk = chunk.replace("#NAME?", "__EXCEL_NAME_ERR__")
        chunk = chunk.replace("#CIRC!", "__EXCEL_CIRC_ERR__")
        chunk = chunk.replace("#N/A", "__EXCEL_NA_ERR__")
        chunk = chunk.replace("#ERROR!", "__EXCEL_GENERIC_ERR__")
        return chunk

    def _process_ops(chunk: str) -> str:
        # 6. Caret ^ -> **
        chunk = chunk.replace("^", "**")

        # 7. Not equal <> -> !=
        chunk = chunk.replace("<>", "!=")

        # 8. Standalone = -> == (while preserving <=, >=, !=, ==)
        chunk = re.sub(r'(?<![<>!=])=(?![=])', '==', chunk)
        return chunk

    quote_pat = re.compile(r'("(?:""|[^"])*"|\'(?:\'\'|[^\'])*\')')

    def _map_unquoted(text: str, fn: Callable[[str], str]) -> str:
        parts = []
        last_end = 0
        for m in quote_pat.finditer(text):
            parts.append(fn(text[last_end:m.start()]))
            parts.append(m.group(0))
            last_end = m.end()
        parts.append(fn(text[last_end:]))
        return "".join(parts)

    # Step 0: Rewrite cross-sheet references outside quotes into double-quoted _XSHEET_* calls
    step0 = xsheet_pat.sub(_xsheet_repl, cleaned)
    # Steps 1-3: Rewrite local ranges, single refs, and error tokens outside quotes
    step1_3 = _map_unquoted(step0, _process_refs_and_errors)
    # Steps 4-5: Rewrite trailing % and unary minus before ^ (helpers skip quoted literals internally)
    step4_5 = _wrap_unary_minus_before_pow(_rewrite_trailing_percents(step1_3))
    # Steps 6-8: Rewrite operators outside quotes
    step6_8 = _map_unquoted(step4_5, _process_ops)
    # Step 9: Convert Excel double-quoted strings ("a""b", "C:\temp\") into Python AST-safe strings
    return re.sub(
        r'"(?:""|[^"])*"',
        lambda m: json.dumps(m.group(0)[1:-1].replace('""', '"')),
        step6_8,
    )


class ToolTip:
    """Screen-edge-clamped tooltip for interactive spreadsheet buttons."""

    def __init__(self, widget, text, delay=350):
        self.widget = widget
        self.text = text
        self.delay = delay
        self.tooltip_window = None
        self.scheduled_id = None
        self.label = None
        widget.bind('<Enter>', self._on_enter, add=True)
        widget.bind('<Leave>', self._on_leave, add=True)
        widget.bind('<Button>', self._on_leave, add=True)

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
            font=("Segoe UI", 9), padx=8, pady=5,
            wraplength=320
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
# Formula Engine & Evaluator
# =============================================================================

class _CircularReferenceError(BaseException):
    """Internal control-flow signal raised when evaluating a circular cell reference."""

    def __init__(self, target_coord: Tuple[int, ...]):
        self.target_coord = target_coord
        super().__init__(f"Circular reference at {target_coord}")


class FormulaEngine:
    """Safe, AST-based Excel formula evaluator with circular dependency detection."""

    ERROR_DIV_ZERO = "#DIV/0!"
    ERROR_VALUE = "#VALUE!"
    ERROR_NAME = "#NAME?"
    ERROR_REF = "#REF!"
    ERROR_CIRC = "#CIRC!"
    ERROR_NA = "#N/A"
    ERROR_GENERIC = "#ERROR!"

    _ALL_ERRORS = (
        ERROR_DIV_ZERO,
        ERROR_VALUE,
        ERROR_NAME,
        ERROR_REF,
        ERROR_CIRC,
        ERROR_NA,
        ERROR_GENERIC,
    )

    _AST_ERROR_TOKENS = {
        "__EXCEL_REF_ERR__": ERROR_REF,
        "__EXCEL_DIV0_ERR__": ERROR_DIV_ZERO,
        "__EXCEL_VALUE_ERR__": ERROR_VALUE,
        "__EXCEL_NAME_ERR__": ERROR_NAME,
        "__EXCEL_CIRC_ERR__": ERROR_CIRC,
        "__EXCEL_NA_ERR__": ERROR_NA,
        "__EXCEL_GENERIC_ERR__": ERROR_GENERIC,
    }

    MAX_AST_NODES = 500
    MAX_EXPONENT = 1000
    MAX_RANGE_CELLS = 50000

    _AST_CACHE: Dict[str, Tuple[Optional[ast.Expression], Optional[str], Set[Tuple[int, int]], List[Tuple[int, int, int, int]], List[Tuple[int, int]], List[Tuple[int, int]], bool]] = {}
    _MAX_AST_CACHE = 4096

    @classmethod
    def _compile_formula(cls, cleaned_expr: str) -> Tuple[Optional[ast.Expression], Optional[str], Set[Tuple[int, int]], List[Tuple[int, int, int, int]], List[Tuple[int, int]], List[Tuple[int, int]], bool]:
        """Compile a cleaned formula expression into an AST and dependency metadata, with bounded caching."""
        cached = cls._AST_CACHE.get(cleaned_expr)
        if cached is not None:
            return cached

        processed_expr = preprocess_excel_formula(cleaned_expr)
        try:
            tree = ast.parse(processed_expr, mode="eval")
        except SyntaxError:
            res: Tuple[Optional[ast.Expression], Optional[str], Set[Tuple[int, int]], List[Tuple[int, int, int, int]], List[Tuple[int, int]], List[Tuple[int, int]], bool] = (
                None, cls.ERROR_VALUE, set(), [], [], [], False
            )
            if len(cls._AST_CACHE) >= cls._MAX_AST_CACHE:
                cls._AST_CACHE.pop(next(iter(cls._AST_CACHE)))
            cls._AST_CACHE[cleaned_expr] = res
            return res

        if sum(1 for _ in ast.walk(tree)) > cls.MAX_AST_NODES:
            res = (None, cls.ERROR_VALUE, set(), [], [], [], False)
            if len(cls._AST_CACHE) >= cls._MAX_AST_CACHE:
                cls._AST_CACHE.pop(next(iter(cls._AST_CACHE)))
            cls._AST_CACHE[cleaned_expr] = res
            return res

        single_refs: Set[Tuple[int, int]] = set()
        range_refs: List[Tuple[int, int, int, int]] = []
        col_refs: List[Tuple[int, int]] = []
        row_refs: List[Tuple[int, int]] = []
        has_xsheet: bool = False

        for node in ast.walk(tree):
            if isinstance(node, ast.Name):
                uid = node.id.upper()
                if uid not in ("TRUE", "FALSE") and node.id not in cls._AST_ERROR_TOKENS:
                    parsed = parse_cell_ref(node.id)
                    if parsed is not None:
                        single_refs.add(parsed)
            elif isinstance(node, ast.Call) and isinstance(node.func, ast.Name):
                fname = node.func.id
                if fname.upper() in ("_XSHEET_CELL_", "_XSHEET_RANGE_", "_XSHEET_COLRANGE_", "_XSHEET_ROWRANGE_"):
                    has_xsheet = True
                elif fname == "_RANGE_" and len(node.args) >= 2:
                    a0, a1 = node.args[0], node.args[1]
                    if (
                        isinstance(a0, ast.Constant) and isinstance(a0.value, str)
                        and isinstance(a1, ast.Constant) and isinstance(a1.value, str)
                    ):
                        p1 = parse_cell_ref(a0.value)
                        p2 = parse_cell_ref(a1.value)
                        if p1 is not None and p2 is not None:
                            range_refs.append((min(p1[0], p2[0]), min(p1[1], p2[1]), max(p1[0], p2[0]), max(p1[1], p2[1])))
                elif fname == "_COLRANGE_" and len(node.args) >= 2:
                    a0, a1 = node.args[0], node.args[1]
                    if (
                        isinstance(a0, ast.Constant) and isinstance(a0.value, str)
                        and isinstance(a1, ast.Constant) and isinstance(a1.value, str)
                    ):
                        try:
                            c1 = col_letter_to_index(a0.value)
                            c2 = col_letter_to_index(a1.value)
                            col_refs.append((min(c1, c2), max(c1, c2)))
                        except Exception:
                            pass
                elif fname == "_ROWRANGE_" and len(node.args) >= 2:
                    a0, a1 = node.args[0], node.args[1]
                    if (
                        isinstance(a0, ast.Constant) and isinstance(a0.value, int) and not isinstance(a0.value, bool)
                        and isinstance(a1, ast.Constant) and isinstance(a1.value, int) and not isinstance(a1.value, bool)
                    ):
                        r1 = a0.value - 1
                        r2 = a1.value - 1
                        row_refs.append((min(r1, r2), max(r1, r2)))

        if len(cls._AST_CACHE) >= cls._MAX_AST_CACHE:
            cls._AST_CACHE.pop(next(iter(cls._AST_CACHE)))
        res = (tree, None, single_refs, range_refs, col_refs, row_refs, has_xsheet)
        cls._AST_CACHE[cleaned_expr] = res
        return res

    def __init__(self):
        self.raw_cells: Dict[Tuple[int, int], str] = {}
        self.computed_values: Dict[Tuple[int, int], Any] = {}
        self.cell_styles: Dict[Tuple[int, int], Dict[str, Any]] = {}
        self._eval_stack: Set[Tuple[int, int]] = set()
        self._workbook_resolver: Optional[Callable[[str], Optional["FormulaEngine"]]] = None
        self._shared_eval_stack: Optional[Set[Tuple[int, int, int]]] = None
        self._xsheet_formulas: Set[Tuple[int, int]] = set()
        self._deps_valid: bool = False
        self._tracked_raw_id: int = id(self.raw_cells)
        self._single_deps: Dict[Tuple[int, int], Set[Tuple[int, int]]] = {}
        self._rdeps: Dict[Tuple[int, int], Set[Tuple[int, int]]] = {}
        self._range_deps: Dict[Tuple[int, int], List[Tuple[int, int, int, int]]] = {}
        self._col_deps: Dict[Tuple[int, int], List[Tuple[int, int]]] = {}
        self._row_deps: Dict[Tuple[int, int], List[Tuple[int, int]]] = {}

        # Excel Built-in Functions Registry
        self.functions: Dict[str, Callable] = {
            "SUM": self._fn_sum,
            "AVERAGE": self._fn_average,
            "AVG": self._fn_average,
            "ROUND": self._fn_round,
            "ROUNDUP": self._fn_roundup,
            "ROUNDDOWN": self._fn_rounddown,
            "MIN": self._fn_min,
            "MAX": self._fn_max,
            "COUNT": self._fn_count,
            "COUNTA": self._fn_counta,
            "ABS": self._fn_abs,
            "SQRT": self._fn_sqrt,
            "POWER": self._fn_power,
            "MOD": self._fn_mod,
            "INT": self._fn_int,
            "PRODUCT": self._fn_product,
            "MEDIAN": self._fn_median,
            "STDEV": self._fn_stdev,
            "VAR": self._fn_var,
            "IF": self._fn_if,
            "IFERROR": self._fn_iferror,
            "IFNA": self._fn_ifna,
            "ISBLANK": self._fn_isblank,
            "ISERROR": self._fn_iserror,
            "ISNA": self._fn_isna,
            "ISNUMBER": self._fn_isnumber,
            "ISTEXT": self._fn_istext,
            "SUMIF": self._fn_sumif,
            "SUMIFS": self._fn_sumifs,
            "COUNTIF": self._fn_countif,
            "COUNTIFS": self._fn_countifs,
            "AND": self._fn_and,
            "OR": self._fn_or,
            "NOT": self._fn_not,
            "CONCAT": self._fn_concat,
            "CONCATENATE": self._fn_concat,
            "LEN": self._fn_len,
            "UPPER": self._fn_upper,
            "LOWER": self._fn_lower,
            "TRIM": self._fn_trim,
            "LEFT": self._fn_left,
            "RIGHT": self._fn_right,
            "MID": self._fn_mid,
            "FIND": self._fn_find,
            "SUBSTITUTE": self._fn_substitute,
            "SPARKLINE": self._fn_sparkline,
            "AVERAGEIF": self._fn_averageif,
            "AVERAGEIFS": self._fn_averageifs,
            "SUMPRODUCT": self._fn_sumproduct,
            "COUNTBLANK": self._fn_countblank,
            "IFS": self._fn_ifs,
            "SWITCH": self._fn_switch,
            "PROPER": self._fn_proper,
            "TEXTJOIN": self._fn_textjoin,
            "SEARCH": self._fn_search,
            "VALUE": self._fn_value,
            "LARGE": self._fn_large,
            "SMALL": self._fn_small,
            "RANK": self._fn_rank,
            "FLOOR": self._fn_floor,
            "CEILING": self._fn_ceiling,
            "ROW": self._fn_row,
            "COLUMN": self._fn_column,
            "VLOOKUP": self._fn_vlookup,
            "HLOOKUP": self._fn_hlookup,
            "XLOOKUP": self._fn_xlookup,
            "INDEX": self._fn_index,
            "MATCH": self._fn_match,
            "PMT": self._fn_pmt,
            "DATE": self._fn_date,
            "TODAY": self._fn_today,
            "NOW": self._fn_now,
            "YEAR": self._fn_year,
            "MONTH": self._fn_month,
            "DAY": self._fn_day,
            "DAYS": self._fn_days,
            "DATEDIF": self._fn_datedif,
            "WEEKDAY": self._fn_weekday,
            "EDATE": self._fn_edate,
            "EOMONTH": self._fn_eomonth,
            "TIME": self._fn_time,
            "HOUR": self._fn_hour,
            "MINUTE": self._fn_minute,
            "SECOND": self._fn_second,
            "DATEVALUE": self._fn_datevalue,
        }

    # -------------------------------------------------------------------------
    # Value Flattening & Extraction Helpers
    # -------------------------------------------------------------------------

    def _flatten_values(self, args: Any) -> List[Any]:
        """Flatten nested iterables (tuples, lists) and unwrap blank cell sentinels."""
        result = []
        if isinstance(args, (list, tuple)):
            for item in args:
                result.extend(self._flatten_values(item))
        elif args is _BLANK:
            result.append("")
        else:
            result.append(args)
        return result

    def _find_first_error(self, args: Any) -> Optional[str]:
        """Return the first Excel error string encountered across nested args/ranges, if any."""
        for x in self._flatten_values(args):
            if isinstance(x, str) and x in self._ALL_ERRORS:
                return x
        return None

    @staticmethod
    def _parse_numeric_str(raw_str: str) -> Optional[float]:
        """Parse numeric string (handling $, €, £, ¥, commas, and trailing %) into a finite float."""
        if "_" in raw_str:
            return None
        s = raw_str.strip()
        for sym in ("$", "€", "£", "¥", ","):
            s = s.replace(sym, "")
        s = s.strip()
        if not s:
            return None
        is_pct = s.endswith("%")
        if is_pct:
            s = s[:-1].strip()
            if not s:
                return None
        try:
            f = float(s)
            if is_pct:
                f /= 100.0
            return f if math.isfinite(f) else None
        except ValueError:
            return None

    def _to_numbers(self, args: Any) -> List[float]:
        """Extract all finite numeric values from args, converting string numbers if valid."""
        flat = self._flatten_values(args)
        nums = []
        for x in flat:
            if x is None or x is _BLANK or x == "" or isinstance(x, bool):
                continue
            if isinstance(x, (int, float)):
                f = float(x)
                if math.isfinite(f):
                    nums.append(f)
            elif isinstance(x, str):
                f = self._parse_numeric_str(x)
                if f is not None:
                    nums.append(f)
        return nums

    def _to_scalar_number(self, val: Any) -> Optional[float]:
        """Convert a scalar argument (or 1-cell range) to finite float, coercing blank/empty to 0.0."""
        if isinstance(val, (list, tuple)):
            flat = self._flatten_values(val)
            if len(flat) != 1:
                return None
            val = flat[0]
        if val is None or val is _BLANK or val == "":
            return 0.0
        if isinstance(val, bool):
            return 1.0 if val else 0.0
        if isinstance(val, (int, float)):
            f = float(val)
            return f if math.isfinite(f) else None
        if isinstance(val, str):
            if not val.strip():
                return 0.0
            return self._parse_numeric_str(val)
        return None

    def _safe_pow(self, base: float, exp: float) -> Union[float, str]:
        """Safely compute base ** exp with Excel error handling for complex/overflow/div0."""
        if not (math.isfinite(base) and math.isfinite(exp)):
            return self.ERROR_VALUE
        if abs(exp) > self.MAX_EXPONENT or (abs(base) > 1e50 and abs(exp) > 10):
            return self.ERROR_VALUE
        if base == 0.0 and exp < 0.0:
            return self.ERROR_DIV_ZERO
        try:
            res = base ** exp
        except ZeroDivisionError:
            return self.ERROR_DIV_ZERO
        except (OverflowError, ValueError):
            return self.ERROR_VALUE
        if isinstance(res, complex):
            return self.ERROR_VALUE
        f_res = float(res)
        if not math.isfinite(f_res):
            return self.ERROR_VALUE
        return f_res

    def _decimal_round_mode(self, val: Any, digits: Any, rounding_mode: str) -> Union[float, str]:
        """Round val away from / toward zero using decimal.Decimal quantization."""
        err = self._find_first_error((val, digits))
        if err is not None:
            return err
        num = self._to_scalar_number(val)
        d_num = self._to_scalar_number(digits)
        if num is None or d_num is None:
            return self.ERROR_VALUE
        d = int(d_num)
        if abs(d) > 300:
            return self.ERROR_VALUE
        try:
            dec_val = decimal.Decimal(str(num))
            quant = decimal.Decimal(f"1e{-d}")
            with decimal.localcontext() as ctx:
                ctx.prec = max(ctx.prec, dec_val.adjusted() + d + 2)
                rounded = dec_val.quantize(quant, rounding=rounding_mode)
            f_res = float(rounded)
            return f_res if math.isfinite(f_res) else self.ERROR_VALUE
        except Exception:
            return self.ERROR_VALUE

    # -------------------------------------------------------------------------
    # Built-in Formula Functions
    # -------------------------------------------------------------------------

    def _fn_sum(self, *args) -> Union[float, str]:
        err = self._find_first_error(args)
        if err is not None:
            return err
        nums = self._to_numbers(args)
        return sum(nums)

    def _fn_average(self, *args) -> Union[float, str]:
        err = self._find_first_error(args)
        if err is not None:
            return err
        nums = self._to_numbers(args)
        if not nums:
            return self.ERROR_DIV_ZERO
        return sum(nums) / len(nums)

    def _fn_round(self, val: Any, digits: Any = 0) -> Union[float, str]:
        return self._decimal_round_mode(val, digits, decimal.ROUND_HALF_UP)

    def _fn_roundup(self, val: Any, digits: Any = 0) -> Union[float, str]:
        return self._decimal_round_mode(val, digits, decimal.ROUND_UP)

    def _fn_rounddown(self, val: Any, digits: Any = 0) -> Union[float, str]:
        return self._decimal_round_mode(val, digits, decimal.ROUND_DOWN)

    def _fn_min(self, *args) -> Union[float, str]:
        err = self._find_first_error(args)
        if err is not None:
            return err
        nums = self._to_numbers(args)
        return min(nums) if nums else 0.0

    def _fn_max(self, *args) -> Union[float, str]:
        err = self._find_first_error(args)
        if err is not None:
            return err
        nums = self._to_numbers(args)
        return max(nums) if nums else 0.0

    def _fn_count(self, *args) -> int:
        return len(self._to_numbers(args))

    def _fn_counta(self, *args) -> int:
        flat = self._flatten_values(args)
        return sum(1 for x in flat if x is not None and str(x).strip() != "")

    def _fn_abs(self, val: Any) -> Union[float, str]:
        err = self._find_first_error(val)
        if err is not None:
            return err
        num = self._to_scalar_number(val)
        if num is None:
            return self.ERROR_VALUE
        return abs(num)

    def _fn_sqrt(self, val: Any) -> Union[float, str]:
        err = self._find_first_error(val)
        if err is not None:
            return err
        num = self._to_scalar_number(val)
        if num is None or num < 0:
            return self.ERROR_VALUE
        return math.sqrt(num)

    def _fn_power(self, base: Any, exp: Any) -> Union[float, str]:
        err = self._find_first_error((base, exp))
        if err is not None:
            return err
        b = self._to_scalar_number(base)
        e = self._to_scalar_number(exp)
        if b is None or e is None:
            return self.ERROR_VALUE
        return self._safe_pow(b, e)

    def _fn_mod(self, x: Any, y: Any) -> Union[float, str]:
        err = self._find_first_error((x, y))
        if err is not None:
            return err
        a = self._to_scalar_number(x)
        b = self._to_scalar_number(y)
        if a is None or b is None:
            return self.ERROR_VALUE
        if b == 0:
            return self.ERROR_DIV_ZERO
        return a % b

    def _fn_int(self, val: Any) -> Union[int, str]:
        err = self._find_first_error(val)
        if err is not None:
            return err
        num = self._to_scalar_number(val)
        if num is None:
            return self.ERROR_VALUE
        return math.floor(num)

    def _fn_product(self, *args) -> Union[float, str]:
        err = self._find_first_error(args)
        if err is not None:
            return err
        nums = self._to_numbers(args)
        if not nums:
            return 0.0
        p = 1.0
        for n in nums:
            p *= n
        return p if math.isfinite(p) else self.ERROR_VALUE

    def _fn_median(self, *args) -> Union[float, str]:
        err = self._find_first_error(args)
        if err is not None:
            return err
        nums = sorted(self._to_numbers(args))
        n = len(nums)
        if n == 0:
            return self.ERROR_DIV_ZERO
        mid = n // 2
        return (nums[mid - 1] + nums[mid]) / 2.0 if n % 2 == 0 else nums[mid]

    def _fn_stdev(self, *args) -> Union[float, str]:
        err = self._find_first_error(args)
        if err is not None:
            return err
        nums = self._to_numbers(args)
        if len(nums) < 2:
            return self.ERROR_DIV_ZERO
        mean = sum(nums) / len(nums)
        variance = sum((x - mean) ** 2 for x in nums) / (len(nums) - 1)
        return math.sqrt(variance)

    def _fn_var(self, *args) -> Union[float, str]:
        err = self._find_first_error(args)
        if err is not None:
            return err
        nums = self._to_numbers(args)
        if len(nums) < 2:
            return self.ERROR_DIV_ZERO
        mean = sum(nums) / len(nums)
        return sum((x - mean) ** 2 for x in nums) / (len(nums) - 1)

    @staticmethod
    def _is_truthy(val: Any) -> bool:
        if val is None or val is _BLANK or val == "":
            return False
        if isinstance(val, bool):
            return val
        if isinstance(val, (int, float)):
            return val != 0
        if isinstance(val, str):
            low = val.strip().lower()
            if low in ("false", "0", ""):
                return False
            return True
        return bool(val)

    @staticmethod
    def _try_parse_number(val: Any) -> Optional[float]:
        if val is None or val is _BLANK or val == "" or isinstance(val, bool):
            return None
        if isinstance(val, (int, float)):
            f = float(val)
            return f if math.isfinite(f) else None
        if isinstance(val, str):
            if "_" in val:
                return None
            s = val.strip()
            for sym in ("$", "€", "£", "¥", ","):
                s = s.replace(sym, "")
            s = s.strip()
            if not s:
                return None
            try:
                f = float(s)
                return f if math.isfinite(f) else None
            except ValueError:
                return None
        return None

    @staticmethod
    def _excel_wildcard_regex(pattern: str) -> re.Pattern:
        """Compile an Excel wildcard string (*, ?, ~ escape) into a case-insensitive full-match regex."""
        out = ["^"]
        i = 0
        n = len(pattern)
        while i < n:
            ch = pattern[i]
            if ch == "~" and i + 1 < n:
                out.append(re.escape(pattern[i + 1]))
                i += 2
            elif ch == "*":
                out.append(".*")
                i += 1
            elif ch == "?":
                out.append(".")
                i += 1
            else:
                out.append(re.escape(ch))
                i += 1
        out.append("$")
        return re.compile("".join(out), re.IGNORECASE | re.DOTALL)

    def _values_equal_excel(self, cell_val: Any, target: Any, allow_wildcards: bool = False) -> bool:
        """Exact Excel lookup equality: numeric equality, or case-insensitive text (+ optional wildcards); blanks != 0."""
        cv = "" if cell_val is None or cell_val is _BLANK else cell_val
        tv = "" if target is None or target is _BLANK else target

        if isinstance(cv, bool) or isinstance(tv, bool):
            return isinstance(cv, bool) and isinstance(tv, bool) and cv == tv

        t_num = self._try_parse_number(tv)
        c_num = self._try_parse_number(cv)
        if t_num is not None and c_num is not None:
            return c_num == t_num
        if (t_num is not None) != (c_num is not None):
            # Numeric 0 must NOT match an empty/blank cell or unrelated string
            if cv == "" or tv == "":
                return False
            return str(cv).strip().lower() == str(tv).strip().lower()

        cs = str(cv).strip()
        ts = str(tv).strip()
        if allow_wildcards and ("*" in ts or "?" in ts or "~" in ts):
            return bool(self._excel_wildcard_regex(ts).match(cs))
        return cs.lower() == ts.lower()

    def _matches_criteria(self, cv: Any, criteria: Any) -> bool:
        """Evaluate Excel COUNTIF/SUMIF/AVERAGEIF/COUNTIFS/SUMIFS criterion against cell value."""
        if isinstance(criteria, bool):
            return self._values_equal_excel(cv, criteria, allow_wildcards=False)
        crit_str = "" if criteria is None or criteria is _BLANK else str(criteria).strip()
        try:
            for op in (">=", "<=", ">", "<"):
                if crit_str.startswith(op):
                    if cv is None or cv is _BLANK or cv == "" or isinstance(cv, bool):
                        return False
                    rhs = crit_str[len(op):].strip()
                    t_num = self._try_parse_number(rhs)
                    c_num = self._try_parse_number(cv)
                    if t_num is not None:
                        if c_num is None:
                            return False
                        if op == ">=":
                            return c_num >= t_num
                        if op == "<=":
                            return c_num <= t_num
                        if op == ">":
                            return c_num > t_num
                        return c_num < t_num
                    if c_num is not None:
                        return False
                    cs, rs = str(cv).lower(), rhs.lower()
                    if op == ">=":
                        return cs >= rs
                    if op == "<=":
                        return cs <= rs
                    if op == ">":
                        return cs > rs
                    return cs < rs
            if crit_str.startswith("<>"):
                rhs = crit_str[2:].strip()
                return not self._values_equal_excel(cv, rhs, allow_wildcards=True)
            if crit_str.startswith("="):
                rhs = crit_str[1:].strip()
                return self._values_equal_excel(cv, rhs, allow_wildcards=True)
            return self._values_equal_excel(cv, crit_str if criteria is not None else "", allow_wildcards=True)
        except Exception:
            return str(cv).lower() == crit_str.lower()

    def _fn_if(self, cond: Any, t_val: Any = True, f_val: Any = False) -> Any:
        return t_val if self._is_truthy(cond) else f_val

    def _fn_iferror(self, val: Any, alt_val: Any = "") -> Any:
        if isinstance(val, str) and val in self._ALL_ERRORS:
            return alt_val
        return val

    def _fn_ifna(self, val: Any, alt_val: Any = "") -> Any:
        if val == self.ERROR_NA:
            return alt_val
        return val

    def _fn_isblank(self, val: Any) -> bool:
        return val is _BLANK or val == ""

    def _fn_iserror(self, val: Any) -> bool:
        return isinstance(val, str) and val in self._ALL_ERRORS

    def _fn_isna(self, val: Any) -> bool:
        return val == self.ERROR_NA

    def _fn_isnumber(self, val: Any) -> bool:
        return isinstance(val, (int, float)) and not isinstance(val, bool)

    def _fn_istext(self, val: Any) -> bool:
        return isinstance(val, str) and val not in self._ALL_ERRORS

    def _fn_sumif(self, criteria_range: Any, criteria: Any, sum_range: Any = None) -> float:
        c_vals = self._flatten_values(criteria_range)
        s_vals = self._flatten_values(sum_range) if sum_range is not None else c_vals
        total = 0.0
        for cv, sv in zip(c_vals, s_vals):
            if self._matches_criteria(cv, criteria):
                num = self._try_parse_number(sv)
                if num is not None:
                    total += num
        return total

    def _fn_sumifs(self, sum_range: Any, *args) -> Union[float, str]:
        if len(args) < 2 or len(args) % 2 != 0:
            return self.ERROR_VALUE
        s_vals = self._flatten_values(sum_range)
        pairs = []
        for idx in range(0, len(args), 2):
            cr = self._flatten_values(args[idx])
            pairs.append((cr, args[idx + 1]))
        total = 0.0
        for i, sv in enumerate(s_vals):
            if all(i < len(cr) and self._matches_criteria(cr[i], crit) for cr, crit in pairs):
                num = self._try_parse_number(sv)
                if num is not None:
                    total += num
        return total

    def _fn_countif(self, criteria_range: Any, criteria: Any) -> int:
        c_vals = self._flatten_values(criteria_range)
        return sum(1 for cv in c_vals if self._matches_criteria(cv, criteria))

    def _fn_countifs(self, *args) -> Union[int, str]:
        if len(args) < 2 or len(args) % 2 != 0:
            return self.ERROR_VALUE
        pairs = [(self._flatten_values(args[i]), args[i + 1]) for i in range(0, len(args), 2)]
        n = min(len(cr) for cr, _ in pairs)
        count = 0
        for i in range(n):
            if all(self._matches_criteria(cr[i], crit) for cr, crit in pairs):
                count += 1
        return count

    def _fn_and(self, *args) -> bool:
        flat = self._flatten_values(args)
        vals = [x for x in flat if x != "" and not (isinstance(x, str) and x.lower() not in ("true", "false"))]
        return bool(vals) and all(self._is_truthy(x) for x in flat if x != "")

    def _fn_or(self, *args) -> bool:
        flat = self._flatten_values(args)
        return any(self._is_truthy(x) for x in flat if x != "")

    def _fn_not(self, val: Any) -> bool:
        return not self._is_truthy(val)

    def _fn_concat(self, *args) -> str:
        flat = self._flatten_values(args)
        return "".join(str(x) for x in flat if x is not None)

    def _fn_len(self, s: Any) -> int:
        return len(str(s)) if s is not None else 0

    def _fn_upper(self, s: Any) -> str:
        return str(s).upper() if s is not None else ""

    def _fn_lower(self, s: Any) -> str:
        return str(s).lower() if s is not None else ""

    def _fn_trim(self, s: Any) -> str:
        return "" if s is None or s is _BLANK else " ".join(str(s).split())

    def _fn_left(self, s: Any, n: Any = 1) -> str:
        try:
            num = int(float(self._to_numbers(n)[0]))
            return str(s)[:max(0, num)]
        except Exception:
            return str(s)[:1]

    def _fn_right(self, s: Any, n: Any = 1) -> str:
        try:
            num = int(float(self._to_numbers(n)[0]))
            return str(s)[-num:] if num > 0 else ""
        except Exception:
            return str(s)[-1:] if str(s) else ""

    def _fn_mid(self, s: Any, start_num: Any, num_chars: Any) -> Union[str, str]:
        try:
            start = int(float(self._to_numbers(start_num)[0])) - 1
            count = int(float(self._to_numbers(num_chars)[0]))
            if start < 0 or count < 0:
                return self.ERROR_VALUE
            return str(s)[start:start + count]
        except Exception:
            return self.ERROR_VALUE

    def _fn_find(self, find_text: Any, within_text: Any, start_num: Any = 1) -> Union[int, str]:
        try:
            start = int(float(self._to_numbers(start_num)[0])) - 1
            if start < 0:
                return self.ERROR_VALUE
            pos = str(within_text).find(str(find_text), start)
            return pos + 1 if pos >= 0 else self.ERROR_VALUE
        except Exception:
            return self.ERROR_VALUE

    def _fn_substitute(self, text: Any, old_text: Any, new_text: Any, instance_num: Any = None) -> Union[str, str]:
        src = str(text)
        old = str(old_text)
        new = str(new_text)
        if not old:
            return src
        if instance_num is None or instance_num == "":
            return src.replace(old, new)
        try:
            target_inst = int(float(self._to_numbers(instance_num)[0]))
            if target_inst < 1:
                return self.ERROR_VALUE
        except Exception:
            return self.ERROR_VALUE
        idx = -1
        pos = 0
        for _ in range(target_inst):
            idx = src.find(old, pos)
            if idx == -1:
                return src
            pos = idx + len(old)
        return src[:idx] + new + src[idx + len(old):]

    def _fn_sparkline(self, *args) -> str:
        """Render inline Unicode block sparklines from a numeric range (e.g. ▂▄▆█▃)."""
        err = self._find_first_error(args)
        if err is not None:
            return err
        nums = self._to_numbers(args)
        if not nums:
            return ""
        min_v = min(nums)
        max_v = max(nums)
        diff = max_v - min_v
        bars = [" ", "▂", "▃", "▄", "▅", "▆", "▇", "█"]
        if diff == 0:
            return bars[3] * len(nums)
        res = []
        for x in nums:
            idx = int((x - min_v) / diff * (len(bars) - 1))
            idx = max(0, min(len(bars) - 1, idx))
            res.append(bars[idx])
        return "".join(res)

    def _fn_averageif(self, criteria_range: Any, criteria: Any, avg_range: Any = None) -> Union[float, str]:
        c_vals = self._flatten_values(criteria_range)
        a_vals = self._flatten_values(avg_range) if avg_range is not None else c_vals
        matching_nums = []
        for cv, av in zip(c_vals, a_vals):
            if self._matches_criteria(cv, criteria):
                num = self._try_parse_number(av)
                if num is not None:
                    matching_nums.append(num)
        if not matching_nums:
            return self.ERROR_DIV_ZERO
        return sum(matching_nums) / len(matching_nums)

    def _fn_vlookup(self, lookup_val: Any, cell_range: Any, col_idx: Any, range_lookup: Any = False) -> Any:
        if not hasattr(cell_range, "matrix"):
            return self.ERROR_REF
        matrix = cell_range.matrix
        try:
            col_target = int(float(self._to_numbers(col_idx)[0])) - 1
        except Exception:
            return self.ERROR_VALUE
        if col_target < 0:
            return self.ERROR_VALUE

        approx = self._is_truthy(range_lookup)
        if not approx:
            for row in matrix:
                if not row:
                    continue
                if self._values_equal_excel(row[0], lookup_val, allow_wildcards=True):
                    if col_target < len(row):
                        return row[col_target]
                    return self.ERROR_REF
            return self.ERROR_NA

        # Approximate match on sorted ascending leftmost column
        l_num = self._try_parse_number(lookup_val)
        best_row = None
        for row in matrix:
            if not row or row[0] == "" or row[0] is _BLANK:
                continue
            r_num = self._try_parse_number(row[0])
            if l_num is not None and r_num is not None:
                if r_num <= l_num:
                    best_row = row
                else:
                    break
            elif l_num is None and r_num is None:
                if str(row[0]).strip().lower() <= str(lookup_val).strip().lower():
                    best_row = row
                else:
                    break
        if best_row is not None:
            if col_target < len(best_row):
                return best_row[col_target]
            return self.ERROR_REF
        return self.ERROR_NA

    def _fn_index(self, cell_range: Any, row_num: Any, col_num: Any = None) -> Any:
        if hasattr(cell_range, "matrix"):
            matrix = cell_range.matrix
            try:
                r_n = int(float(self._to_numbers(row_num)[0]))
                if col_num is None:
                    if len(matrix) == 1 and len(matrix[0]) > 1:
                        # Single-row horizontal range: INDEX(A1:E1, 3) selects 3rd column
                        c_idx = r_n - 1
                        if 0 <= c_idx < len(matrix[0]):
                            return matrix[0][c_idx]
                        return self.ERROR_REF
                    r_idx = r_n - 1
                    c_idx = 0
                else:
                    r_idx = r_n - 1
                    c_idx = int(float(self._to_numbers(col_num)[0])) - 1
                if 0 <= r_idx < len(matrix) and 0 <= c_idx < len(matrix[r_idx]):
                    return matrix[r_idx][c_idx]
                return self.ERROR_REF
            except Exception:
                return self.ERROR_VALUE
        flat = self._flatten_values(cell_range)
        try:
            idx = int(float(self._to_numbers(row_num)[0])) - 1
            if 0 <= idx < len(flat):
                return flat[idx]
            return self.ERROR_REF
        except Exception:
            return self.ERROR_VALUE

    def _fn_match(self, lookup_val: Any, lookup_range: Any, match_type: Any = 0) -> Union[int, str]:
        flat = self._flatten_values(lookup_range)
        try:
            mtype = int(float(self._to_numbers(match_type)[0])) if match_type is not None else 0
        except Exception:
            mtype = 0

        if mtype == 0:
            for i, val in enumerate(flat):
                if self._values_equal_excel(val, lookup_val, allow_wildcards=True):
                    return i + 1
            return self.ERROR_NA

        l_num = self._try_parse_number(lookup_val)
        best_pos: Optional[int] = None
        if mtype > 0:
            # Ascending: largest value <= lookup_val
            for i, val in enumerate(flat):
                if val == "":
                    continue
                v_num = self._try_parse_number(val)
                if l_num is not None and v_num is not None:
                    if v_num <= l_num:
                        best_pos = i + 1
                    else:
                        break
                elif l_num is None and v_num is None:
                    if str(val).strip().lower() <= str(lookup_val).strip().lower():
                        best_pos = i + 1
                    else:
                        break
        else:
            # Descending: smallest value >= lookup_val
            for i, val in enumerate(flat):
                if val == "":
                    continue
                v_num = self._try_parse_number(val)
                if l_num is not None and v_num is not None:
                    if v_num >= l_num:
                        best_pos = i + 1
                    else:
                        break
                elif l_num is None and v_num is None:
                    if str(val).strip().lower() >= str(lookup_val).strip().lower():
                        best_pos = i + 1
                    else:
                        break

        return best_pos if best_pos is not None else self.ERROR_NA

    def _fn_xlookup(
        self,
        lookup_val: Any,
        lookup_array: Any,
        return_array: Any,
        if_not_found: Any = None,
        match_mode: Any = 0,
        search_mode: Any = 1,
    ) -> Any:
        l_vals = self._flatten_values(lookup_array)
        r_vals = self._flatten_values(return_array)
        try:
            mmode = int(float(self._to_numbers(match_mode)[0])) if match_mode is not None else 0
        except Exception:
            mmode = 0
        try:
            smode = int(float(self._to_numbers(search_mode)[0])) if search_mode is not None else 1
        except Exception:
            smode = 1

        indices = range(len(l_vals) - 1, -1, -1) if smode < 0 else range(len(l_vals))
        allow_wc = (mmode == 2)
        for i in indices:
            if self._values_equal_excel(l_vals[i], lookup_val, allow_wildcards=allow_wc):
                return r_vals[i] if i < len(r_vals) else self.ERROR_REF

        if mmode in (-1, 1):
            l_num = self._try_parse_number(lookup_val)
            best_i: Optional[int] = None
            best_key: Any = None
            for i in indices:
                val = l_vals[i]
                if val == "":
                    continue
                v_num = self._try_parse_number(val)
                if l_num is not None and v_num is not None:
                    cand_ok = (v_num <= l_num) if mmode == -1 else (v_num >= l_num)
                    better = best_key is None or ((v_num > best_key) if mmode == -1 else (v_num < best_key))
                    if cand_ok and better:
                        best_key = v_num
                        best_i = i
                elif l_num is None and v_num is None:
                    vs = str(val).strip().lower()
                    ls = str(lookup_val).strip().lower()
                    cand_ok = (vs <= ls) if mmode == -1 else (vs >= ls)
                    better = best_key is None or ((vs > best_key) if mmode == -1 else (vs < best_key))
                    if cand_ok and better:
                        best_key = vs
                        best_i = i
            if best_i is not None:
                return r_vals[best_i] if best_i < len(r_vals) else self.ERROR_REF

        return if_not_found if if_not_found is not None else self.ERROR_NA

    def _fn_hlookup(self, lookup_val: Any, cell_range: Any, row_idx: Any, range_lookup: Any = False) -> Any:
        if not hasattr(cell_range, "matrix"):
            return self.ERROR_REF
        matrix = cell_range.matrix
        if not matrix or not matrix[0]:
            return self.ERROR_NA
        try:
            row_target = int(float(self._to_numbers(row_idx)[0])) - 1
        except Exception:
            return self.ERROR_VALUE
        if row_target < 0:
            return self.ERROR_VALUE

        approx = self._is_truthy(range_lookup)
        header_row = matrix[0]
        if not approx:
            for col_i, header_val in enumerate(header_row):
                if self._values_equal_excel(header_val, lookup_val, allow_wildcards=True):
                    if row_target < len(matrix) and col_i < len(matrix[row_target]):
                        return matrix[row_target][col_i]
                    return self.ERROR_REF
            return self.ERROR_NA

        l_num = self._try_parse_number(lookup_val)
        best_col: Optional[int] = None
        for col_i, header_val in enumerate(header_row):
            if header_val == "" or header_val is _BLANK:
                continue
            r_num = self._try_parse_number(header_val)
            if l_num is not None and r_num is not None:
                if r_num <= l_num:
                    best_col = col_i
                else:
                    break
            elif l_num is None and r_num is None:
                if str(header_val).strip().lower() <= str(lookup_val).strip().lower():
                    best_col = col_i
                else:
                    break
        if best_col is not None:
            if row_target < len(matrix) and best_col < len(matrix[row_target]):
                return matrix[row_target][best_col]
            return self.ERROR_REF
        return self.ERROR_NA

    def _fn_averageifs(self, avg_range: Any, *args) -> Union[float, str]:
        if len(args) < 2 or len(args) % 2 != 0:
            return self.ERROR_VALUE
        a_vals = self._flatten_values(avg_range)
        pairs = [(self._flatten_values(args[i]), args[i + 1]) for i in range(0, len(args), 2)]
        matching_nums = []
        for i, av in enumerate(a_vals):
            if all(i < len(cr) and self._matches_criteria(cr[i], crit) for cr, crit in pairs):
                num = self._try_parse_number(av)
                if num is not None:
                    matching_nums.append(num)
        if not matching_nums:
            return self.ERROR_DIV_ZERO
        return sum(matching_nums) / len(matching_nums)

    def _fn_sumproduct(self, *args) -> Union[float, str]:
        if not args:
            return self.ERROR_VALUE
        err = self._find_first_error(args)
        if err is not None:
            return err
        matrices: List[List[List[Any]]] = []
        for arg in args:
            if hasattr(arg, "matrix"):
                mat = arg.matrix
            elif isinstance(arg, (list, tuple)):
                mat = [list(arg)]
            else:
                mat = [[arg]]
            if not mat or not mat[0]:
                return self.ERROR_VALUE
            matrices.append(mat)
        rows, cols = len(matrices[0]), len(matrices[0][0])
        for mat in matrices[1:]:
            if len(mat) != rows or any(len(row) != cols for row in mat):
                return self.ERROR_VALUE
        total = 0.0
        for r in range(rows):
            for c in range(cols):
                prod = 1.0
                for mat in matrices:
                    v = mat[r][c]
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        num = float(v)
                        prod *= num if math.isfinite(num) else 0.0
                    else:
                        prod *= 0.0
                total += prod
        return total if math.isfinite(total) else self.ERROR_VALUE

    def _fn_countblank(self, cell_range: Any) -> int:
        flat = self._flatten_values(cell_range)
        return sum(1 for x in flat if x is None or x is _BLANK or x == "")

    def _fn_ifs(self, *args) -> Any:
        if len(args) < 2 or len(args) % 2 != 0:
            return self.ERROR_VALUE
        for i in range(0, len(args), 2):
            if self._is_truthy(args[i]):
                return "" if args[i + 1] is _BLANK else args[i + 1]
        return self.ERROR_NA

    def _fn_switch(self, *args) -> Any:
        if len(args) < 3:
            return self.ERROR_VALUE
        target = args[0]
        rest = args[1:]
        i = 0
        while i + 1 < len(rest):
            if self._values_equal_excel(target, rest[i], allow_wildcards=False):
                return "" if rest[i + 1] is _BLANK else rest[i + 1]
            i += 2
        if len(rest) % 2 == 1:
            return "" if rest[-1] is _BLANK else rest[-1]
        return self.ERROR_NA

    def _fn_proper(self, s: Any) -> str:
        return "" if s is None or s is _BLANK else str(s).title()

    def _fn_textjoin(self, delimiter: Any, ignore_empty: Any, *args) -> str:
        delim = "" if delimiter is None or delimiter is _BLANK else str(delimiter)
        ignore = self._is_truthy(ignore_empty)
        parts: List[str] = []
        for item in self._flatten_values(args):
            if item is None or item is _BLANK or item == "":
                if not ignore:
                    parts.append("")
            else:
                parts.append(str(item))
        return delim.join(parts)

    @staticmethod
    def _excel_search_regex(pattern: str) -> re.Pattern:
        out: List[str] = []
        i = 0
        n = len(pattern)
        while i < n:
            ch = pattern[i]
            if ch == "~" and i + 1 < n:
                out.append(re.escape(pattern[i + 1]))
                i += 2
            elif ch == "*":
                out.append(".*?")
                i += 1
            elif ch == "?":
                out.append(".")
                i += 1
            else:
                out.append(re.escape(ch))
                i += 1
        return re.compile("".join(out), re.IGNORECASE | re.DOTALL)

    def _fn_search(self, find_text: Any, within_text: Any, start_num: Any = 1) -> Union[int, str]:
        try:
            start = int(float(self._to_numbers(start_num)[0])) - 1
        except Exception:
            return self.ERROR_VALUE
        within_str = "" if within_text is None or within_text is _BLANK else str(within_text)
        find_str = "" if find_text is None or find_text is _BLANK else str(find_text)
        if start < 0 or start > len(within_str):
            return self.ERROR_VALUE
        if find_str == "":
            return start + 1
        if "*" in find_str or "?" in find_str or "~" in find_str:
            m = self._excel_search_regex(find_str).search(within_str, start)
            return (m.start() + 1) if m else self.ERROR_VALUE
        pos = within_str.lower().find(find_str.lower(), start)
        return (pos + 1) if pos >= 0 else self.ERROR_VALUE

    def _fn_value(self, val: Any) -> Union[float, str]:
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            return float(val) if math.isfinite(val) else self.ERROR_VALUE
        if isinstance(val, str):
            num = self._parse_numeric_str(val)
            if num is not None:
                return num
            dt = self._parse_date_arg(val, allow_numeric=False)
            if dt is not None:
                return self._datetime_to_serial(dt)
        return self.ERROR_VALUE

    def _fn_large(self, array: Any, k: Any) -> Union[float, str]:
        nums = sorted(self._to_numbers(array))
        k_num = self._to_scalar_number(k)
        if k_num is None:
            return self.ERROR_VALUE
        k_int = int(k_num)
        if k_int < 1 or k_int > len(nums):
            return self.ERROR_VALUE
        return nums[-k_int]

    def _fn_small(self, array: Any, k: Any) -> Union[float, str]:
        nums = sorted(self._to_numbers(array))
        k_num = self._to_scalar_number(k)
        if k_num is None:
            return self.ERROR_VALUE
        k_int = int(k_num)
        if k_int < 1 or k_int > len(nums):
            return self.ERROR_VALUE
        return nums[k_int - 1]

    def _fn_rank(self, number: Any, ref: Any, order: Any = 0) -> Union[int, str]:
        num = self._to_scalar_number(number)
        nums = self._to_numbers(ref)
        ord_num = self._to_scalar_number(order)
        if num is None or ord_num is None or not any(x == num for x in nums):
            return self.ERROR_NA
        if int(ord_num) == 0:
            return 1 + sum(1 for x in nums if x > num)
        return 1 + sum(1 for x in nums if x < num)

    def _fn_floor(self, number: Any, significance: Any) -> Union[float, str]:
        n = self._to_scalar_number(number)
        sig = self._to_scalar_number(significance)
        if n is None or sig is None:
            return self.ERROR_VALUE
        if sig == 0:
            return 0.0 if n == 0 else self.ERROR_DIV_ZERO
        if n > 0 and sig < 0:
            return self.ERROR_VALUE
        try:
            dn = decimal.Decimal(str(n))
            ds = decimal.Decimal(str(sig))
            res = float(math.floor(dn / ds) * ds)
            return res if math.isfinite(res) else self.ERROR_VALUE
        except Exception:
            return self.ERROR_VALUE

    def _fn_ceiling(self, number: Any, significance: Any) -> Union[float, str]:
        n = self._to_scalar_number(number)
        sig = self._to_scalar_number(significance)
        if n is None or sig is None:
            return self.ERROR_VALUE
        if n == 0 or sig == 0:
            return 0.0
        if n > 0 and sig < 0:
            return self.ERROR_VALUE
        try:
            dn = decimal.Decimal(str(n))
            ds = decimal.Decimal(str(sig))
            res = float(math.ceil(dn / ds) * ds)
            return res if math.isfinite(res) else self.ERROR_VALUE
        except Exception:
            return self.ERROR_VALUE

    def _fn_row(self, ref: Any = None) -> Union[int, str]:
        if isinstance(ref, CellRange):
            return ref.r1 + 1
        return self.ERROR_VALUE

    def _fn_column(self, ref: Any = None) -> Union[int, str]:
        if isinstance(ref, CellRange):
            return ref.c1 + 1
        return self.ERROR_VALUE

    def _fn_pmt(self, rate: Any, nper: Any, pv: Any, fv: Any = 0, pmt_type: Any = 0) -> Union[float, str]:
        r = self._to_scalar_number(rate)
        n = self._to_scalar_number(nper)
        p = self._to_scalar_number(pv)
        f = self._to_scalar_number(fv)
        t = self._to_scalar_number(pmt_type)
        if r is None or n is None or p is None or f is None or t is None or n == 0:
            return self.ERROR_VALUE
        t_flag = 1.0 if t != 0 else 0.0
        if r == 0:
            res = -(p + f) / n
            return res if math.isfinite(res) else self.ERROR_VALUE
        if 1.0 + r == 0.0:
            return self.ERROR_VALUE
        try:
            pvif = self._safe_pow(1.0 + r, n)
            if isinstance(pvif, str):
                return pvif
            denom = (1.0 + r * t_flag) * (pvif - 1.0)
            if denom == 0.0:
                return self.ERROR_DIV_ZERO
            res = -r * (p * pvif + f) / denom
            return res if math.isfinite(res) else self.ERROR_VALUE
        except Exception:
            return self.ERROR_VALUE

    # -------------------------------------------------------------------------
    # Date & Time Helpers and Functions (Excel 1900 Serial System)
    # -------------------------------------------------------------------------

    _EXCEL_EPOCH_1900 = datetime.date(1899, 12, 30)
    _EXCEL_PRE_MAR1_EPOCH = datetime.date(1899, 12, 31)
    _EXCEL_MAR1_1900 = datetime.date(1900, 3, 1)
    _DATE_STR_FORMATS = (
        "%Y-%m-%d",
        "%Y/%m/%d",
        "%m/%d/%Y",
        "%m-%d-%Y",
        "%d-%b-%Y",
        "%d %b %Y",
        "%b %d, %Y",
        "%B %d, %Y",
        "%m/%d/%y",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%m/%d/%Y %H:%M:%S",
        "%m/%d/%Y %H:%M",
    )
    _TIME_STR_FORMATS = ("%H:%M:%S", "%H:%M", "%I:%M %p", "%I:%M:%S %p")

    @classmethod
    def _date_to_serial_int(cls, d: datetime.date) -> int:
        base = cls._EXCEL_EPOCH_1900 if d >= cls._EXCEL_MAR1_1900 else cls._EXCEL_PRE_MAR1_EPOCH
        return (d - base).days

    @classmethod
    def _datetime_to_serial(cls, dt: datetime.datetime) -> Union[int, float]:
        days = cls._date_to_serial_int(dt.date())
        frac = (dt.hour * 3600 + dt.minute * 60 + dt.second + dt.microsecond / 1_000_000.0) / 86400.0
        if frac == 0.0:
            return days
        return float(days) + frac

    @classmethod
    def _serial_to_datetime(cls, serial: float) -> Optional[datetime.datetime]:
        if not math.isfinite(serial) or serial < 0:
            return None
        int_part = int(math.floor(serial))
        frac = serial - int_part
        secs = round(frac * 86400.0)
        if secs >= 86400:
            int_part += 1
            secs = 0
        if int_part == 0:
            d = cls._EXCEL_EPOCH_1900
        elif int_part < 60:
            d = cls._EXCEL_PRE_MAR1_EPOCH + datetime.timedelta(days=int_part)
        elif int_part == 60:
            d = datetime.date(1900, 2, 28)
        else:
            d = cls._EXCEL_EPOCH_1900 + datetime.timedelta(days=int_part)
        return datetime.datetime.combine(d, datetime.time()) + datetime.timedelta(seconds=secs)

    def _parse_date_arg(self, val: Any, allow_numeric: bool = True) -> Optional[datetime.datetime]:
        if isinstance(val, datetime.datetime):
            return val
        if isinstance(val, datetime.date):
            return datetime.datetime(val.year, val.month, val.day)
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            return self._serial_to_datetime(float(val)) if allow_numeric else None
        if isinstance(val, str):
            s = val.strip()
            if not s:
                return None
            if allow_numeric:
                num = self._try_parse_number(s)
                if num is not None:
                    return self._serial_to_datetime(num)
            try:
                return datetime.datetime.fromisoformat(s)
            except ValueError:
                pass
            for fmt in self._DATE_STR_FORMATS:
                try:
                    return datetime.datetime.strptime(s, fmt)
                except ValueError:
                    continue
            for fmt in self._TIME_STR_FORMATS:
                try:
                    parsed = datetime.datetime.strptime(s, fmt)
                    return datetime.datetime(1899, 12, 30, parsed.hour, parsed.minute, parsed.second)
                except ValueError:
                    continue
        return None

    @staticmethod
    def _add_months_clamped(d: datetime.date, months: int) -> datetime.date:
        total_months = d.year * 12 + (d.month - 1) + months
        ny, nm_zero = divmod(total_months, 12)
        nm = nm_zero + 1
        max_day = calendar.monthrange(ny, nm)[1]
        return datetime.date(ny, nm, min(d.day, max_day))

    def _fn_date(self, year: Any, month: Any, day: Any) -> Union[int, str]:
        yn = self._to_scalar_number(year)
        mn = self._to_scalar_number(month)
        dn = self._to_scalar_number(day)
        if yn is None or mn is None or dn is None:
            return self.ERROR_VALUE
        y, m, d = int(yn), int(mn), int(dn)
        if y < 0 or y >= 10000:
            return self.ERROR_VALUE
        if y < 1900:
            y += 1900
        try:
            total_months = y * 12 + (m - 1)
            ny, nm_zero = divmod(total_months, 12)
            nm = nm_zero + 1
            res = datetime.date(ny, nm, 1) + datetime.timedelta(days=d - 1)
            if res < datetime.date(1900, 1, 1):
                return self.ERROR_VALUE
            return self._date_to_serial_int(res)
        except Exception:
            return self.ERROR_VALUE

    def _fn_today(self) -> int:
        return self._date_to_serial_int(datetime.date.today())

    def _fn_now(self) -> Union[int, float]:
        return self._datetime_to_serial(datetime.datetime.now())

    def _fn_year(self, val: Any) -> Union[int, str]:
        dt = self._parse_date_arg(val)
        return dt.year if dt is not None else self.ERROR_VALUE

    def _fn_month(self, val: Any) -> Union[int, str]:
        dt = self._parse_date_arg(val)
        return dt.month if dt is not None else self.ERROR_VALUE

    def _fn_day(self, val: Any) -> Union[int, str]:
        dt = self._parse_date_arg(val)
        return dt.day if dt is not None else self.ERROR_VALUE

    def _fn_days(self, end_date: Any, start_date: Any) -> Union[int, str]:
        edt = self._parse_date_arg(end_date)
        sdt = self._parse_date_arg(start_date)
        if edt is None or sdt is None:
            return self.ERROR_VALUE
        return (edt.date() - sdt.date()).days

    def _fn_datedif(self, start_date: Any, end_date: Any, unit: Any) -> Union[int, str]:
        sdt = self._parse_date_arg(start_date)
        edt = self._parse_date_arg(end_date)
        if sdt is None or edt is None:
            return self.ERROR_VALUE
        sd, ed = sdt.date(), edt.date()
        if sd > ed:
            return self.ERROR_VALUE
        u = str(unit).strip().upper()
        if u == "D":
            return (ed - sd).days
        if u == "M":
            return (ed.year - sd.year) * 12 + (ed.month - sd.month) - (1 if ed.day < sd.day else 0)
        if u == "Y":
            return (ed.year - sd.year) - (1 if (ed.month, ed.day) < (sd.month, sd.day) else 0)
        if u == "YM":
            months = (ed.year - sd.year) * 12 + (ed.month - sd.month) - (1 if ed.day < sd.day else 0)
            return months % 12
        if u == "YD":
            def _with_year(d: datetime.date, yr: int) -> datetime.date:
                max_d = calendar.monthrange(yr, d.month)[1]
                return datetime.date(yr, d.month, min(d.day, max_d))
            cand = _with_year(sd, ed.year)
            if cand > ed:
                cand = _with_year(sd, ed.year - 1)
            return (ed - cand).days
        if u == "MD":
            if ed.day >= sd.day:
                return ed.day - sd.day
            pm_y, pm_m = (ed.year - 1, 12) if ed.month == 1 else (ed.year, ed.month - 1)
            pm_days = calendar.monthrange(pm_y, pm_m)[1]
            return max(0, pm_days - sd.day) + ed.day
        return self.ERROR_VALUE

    def _fn_weekday(self, val: Any, return_type: Any = 1) -> Union[int, str]:
        dt = self._parse_date_arg(val)
        rt_num = self._to_scalar_number(return_type)
        if dt is None or rt_num is None:
            return self.ERROR_VALUE
        rt = int(rt_num)
        wd = dt.weekday()  # Mon=0 .. Sun=6
        if rt in (1, 17):
            return (wd + 1) % 7 + 1
        if rt in (2, 11):
            return wd + 1
        if rt == 3:
            return wd
        if 12 <= rt <= 16:
            offset = rt - 11
            return (wd - offset) % 7 + 1
        return self.ERROR_VALUE

    def _fn_edate(self, start_date: Any, months: Any) -> Union[int, str]:
        dt = self._parse_date_arg(start_date)
        m_num = self._to_scalar_number(months)
        if dt is None or m_num is None:
            return self.ERROR_VALUE
        try:
            new_d = self._add_months_clamped(dt.date(), int(m_num))
            if new_d < datetime.date(1900, 1, 1):
                return self.ERROR_VALUE
            return self._date_to_serial_int(new_d)
        except Exception:
            return self.ERROR_VALUE

    def _fn_eomonth(self, start_date: Any, months: Any) -> Union[int, str]:
        dt = self._parse_date_arg(start_date)
        m_num = self._to_scalar_number(months)
        if dt is None or m_num is None:
            return self.ERROR_VALUE
        try:
            shifted = self._add_months_clamped(dt.date(), int(m_num))
            last_day = calendar.monthrange(shifted.year, shifted.month)[1]
            new_d = datetime.date(shifted.year, shifted.month, last_day)
            if new_d < datetime.date(1900, 1, 1):
                return self.ERROR_VALUE
            return self._date_to_serial_int(new_d)
        except Exception:
            return self.ERROR_VALUE

    def _fn_time(self, hour: Any, minute: Any, second: Any) -> Union[float, str]:
        h = self._to_scalar_number(hour)
        m = self._to_scalar_number(minute)
        s = self._to_scalar_number(second)
        if h is None or m is None or s is None:
            return self.ERROR_VALUE
        total_sec = int(h) * 3600 + int(m) * 60 + int(s)
        if total_sec < 0:
            return self.ERROR_VALUE
        return (total_sec % 86400) / 86400.0

    def _fn_hour(self, val: Any) -> Union[int, str]:
        dt = self._parse_date_arg(val)
        return dt.hour if dt is not None else self.ERROR_VALUE

    def _fn_minute(self, val: Any) -> Union[int, str]:
        dt = self._parse_date_arg(val)
        return dt.minute if dt is not None else self.ERROR_VALUE

    def _fn_second(self, val: Any) -> Union[int, str]:
        dt = self._parse_date_arg(val)
        return dt.second if dt is not None else self.ERROR_VALUE

    def _fn_datevalue(self, date_text: Any) -> Union[int, str]:
        if not isinstance(date_text, str):
            return self.ERROR_VALUE
        dt = self._parse_date_arg(date_text, allow_numeric=False)
        if dt is None or dt.date() < datetime.date(1900, 1, 1):
            return self.ERROR_VALUE
        return self._date_to_serial_int(dt.date())

    # -------------------------------------------------------------------------
    # Evaluation Core
    # -------------------------------------------------------------------------

    def set_workbook_context(
        self,
        resolver: Optional[Callable[[str], Optional["FormulaEngine"]]],
        shared_stack: Optional[Set[Tuple[int, int, int]]] = None,
    ) -> None:
        """Attach workbook sheet resolver and optional shared cycle-detection stack."""
        self._workbook_resolver = resolver
        self._shared_eval_stack = shared_stack

    def has_cross_sheet_formulas(self) -> bool:
        """Return True if any formula on this sheet references another sheet."""
        return bool(self._xsheet_formulas)

    def invalidate_cross_sheet_formulas(self) -> Set[Tuple[int, int]]:
        """Re-evaluate formulas referencing other sheets and their local dependents."""
        if not self._xsheet_formulas:
            return set()
        dirty = self._collect_dependents(self._xsheet_formulas)
        for d in dirty:
            self.computed_values.pop(d, None)
        for d in dirty:
            if d in self.raw_cells:
                self.evaluate_cell(d[0], d[1])
        return dirty

    def _unregister_formula_deps(self, coord: Tuple[int, int]) -> None:
        """Remove previously registered forward and reverse dependencies for coord."""
        old_refs = self._single_deps.pop(coord, None)
        if old_refs:
            for ref in old_refs:
                rev = self._rdeps.get(ref)
                if rev is not None:
                    rev.discard(coord)
                    if not rev:
                        self._rdeps.pop(ref, None)
        self._range_deps.pop(coord, None)
        self._col_deps.pop(coord, None)
        self._row_deps.pop(coord, None)
        self._xsheet_formulas.discard(coord)

    def _register_formula_deps(self, coord: Tuple[int, int], raw_str: str) -> None:
        """Register formula dependencies for coord if raw_str is a non-empty formula."""
        self._unregister_formula_deps(coord)
        if isinstance(raw_str, str) and raw_str.startswith("=") and raw_str[1:].strip():
            _, _, srefs, rrefs, crefs, rowrefs, has_xsheet = self._compile_formula(raw_str[1:].strip())
            if srefs:
                self._single_deps[coord] = set(srefs)
                for ref in srefs:
                    self._rdeps.setdefault(ref, set()).add(coord)
            if rrefs:
                self._range_deps[coord] = list(rrefs)
            if crefs:
                self._col_deps[coord] = list(crefs)
            if rowrefs:
                self._row_deps[coord] = list(rowrefs)
            if has_xsheet:
                self._xsheet_formulas.add(coord)

    def _collect_dependents(self, seed_coords) -> Set[Tuple[int, int]]:
        """Return seed_coords plus all transitive dependent formula coordinates via BFS."""
        visited: Set[Tuple[int, int]] = set(seed_coords)
        queue: List[Tuple[int, int]] = list(visited)
        idx = 0
        while idx < len(queue):
            r, c = queue[idx]
            idx += 1
            for dep in self._rdeps.get((r, c), ()):
                if dep not in visited:
                    visited.add(dep)
                    queue.append(dep)
            for dep, ranges in self._range_deps.items():
                if dep in visited:
                    continue
                for r1, c1, r2, c2 in ranges:
                    if r1 <= r <= r2 and c1 <= c <= c2:
                        visited.add(dep)
                        queue.append(dep)
                        break
            for dep, cols in self._col_deps.items():
                if dep in visited:
                    continue
                for c1, c2 in cols:
                    if c1 <= c <= c2:
                        visited.add(dep)
                        queue.append(dep)
                        break
            for dep, rows in self._row_deps.items():
                if dep in visited:
                    continue
                for r1, r2 in rows:
                    if r1 <= r <= r2:
                        visited.add(dep)
                        queue.append(dep)
                        break
        return visited

    def set_cell(self, row: int, col: int, raw_value: str):
        """Set raw cell value or formula."""
        raw_str = str(raw_value) if raw_value is not None else ""
        self._deps_valid = False
        self.computed_values.clear()
        if raw_str == "":
            self.raw_cells.pop((row, col), None)
        else:
            self.raw_cells[(row, col)] = raw_str

    def set_cells_incremental(self, updates: Dict[Tuple[int, int], str]) -> Set[Tuple[int, int]]:
        """Apply cell updates and incrementally recalculate only affected cells and dependents."""
        normalized: Dict[Tuple[int, int], str] = {
            coord: (str(val) if val is not None else "")
            for coord, val in updates.items()
        }
        if not self._deps_valid or id(self.raw_cells) != self._tracked_raw_id:
            for coord, raw_str in normalized.items():
                if raw_str == "":
                    self.raw_cells.pop(coord, None)
                else:
                    self.raw_cells[coord] = raw_str
            self.recalculate_all()
            return set(self.raw_cells.keys()) | set(normalized.keys())

        for coord, raw_str in normalized.items():
            if raw_str == "":
                self.raw_cells.pop(coord, None)
            else:
                self.raw_cells[coord] = raw_str
            self._register_formula_deps(coord, raw_str)

        dirty = self._collect_dependents(normalized.keys())
        for d in dirty:
            self.computed_values.pop(d, None)
        self._eval_stack.clear()
        for d in dirty:
            if d in self.raw_cells:
                self.evaluate_cell(d[0], d[1])
        return dirty

    def get_raw(self, row: int, col: int) -> str:
        """Get raw formula or text for cell."""
        return self.raw_cells.get((row, col), "")

    def get_value(self, row: int, col: int) -> Any:
        """Get computed value for cell."""
        if (row, col) in self.computed_values:
            return self.computed_values[(row, col)]
        return self.evaluate_cell(row, col)

    def evaluate_cell(self, row: int, col: int) -> Any:
        """Recursively evaluate cell, detecting circular references and memoizing results."""
        stack: Set[Any] = self._shared_eval_stack if self._shared_eval_stack is not None else self._eval_stack
        key: Tuple[int, ...] = (id(self), row, col) if self._shared_eval_stack is not None else (row, col)
        # Circular reference check MUST precede cache lookup
        if key in stack:
            raise _CircularReferenceError(key)

        if (row, col) in self.computed_values:
            return self.computed_values[(row, col)]

        if (row, col) not in self.raw_cells:
            return ""

        raw = self.raw_cells[(row, col)]
        raw_str = str(raw) if raw is not None else ""
        if raw_str.startswith("'"):
            # Excel-style explicit text escape, e.g. '= literal text
            val = raw_str[1:]
            self.computed_values[(row, col)] = val
            return val
        if not raw_str or not raw_str.startswith("="):
            # Literal constant
            if raw_str == "":
                return ""
            val: Any = raw
            if isinstance(raw, bool):
                val = raw
            elif raw_str.strip().upper() == "TRUE":
                val = True
            elif raw_str.strip().upper() == "FALSE":
                val = False
            elif "_" not in raw_str:
                try:
                    # Parse integer, decimal, or finite scientific notation (e.g. 1e5)
                    if "." in raw_str or "e" in raw_str.lower():
                        parsed = float(raw_str)
                        if math.isfinite(parsed):
                            val = parsed
                    else:
                        val = int(raw_str)
                except ValueError:
                    val = raw
            self.computed_values[(row, col)] = val
            return val

        stack.add(key)
        try:
            computed = self._eval_formula(raw_str[1:], row, col)
        except _CircularReferenceError as exc:
            self.computed_values[(row, col)] = self.ERROR_CIRC
            if exc.target_coord == key:
                computed = self.ERROR_CIRC
            else:
                raise
        except Exception:
            computed = self.ERROR_GENERIC
        finally:
            stack.discard(key)

        if computed is _BLANK:
            computed = ""
        self.computed_values[(row, col)] = computed
        return computed

    def recalculate_all(self):
        """Recalculate all formulas across the entire sheet."""
        self._single_deps.clear()
        self._rdeps.clear()
        self._range_deps.clear()
        self._col_deps.clear()
        self._row_deps.clear()
        self._xsheet_formulas.clear()
        for coord, raw in list(self.raw_cells.items()):
            raw_str = str(raw) if raw is not None else ""
            if raw_str.startswith("=") and raw_str[1:].strip():
                self._register_formula_deps(coord, raw_str)
        self._deps_valid = True
        self._tracked_raw_id = id(self.raw_cells)
        self._eval_stack.clear()
        self.computed_values.clear()
        for coord in list(self.raw_cells.keys()):
            self.evaluate_cell(coord[0], coord[1])

    def get_bounding_box(self) -> Tuple[int, int, int, int]:
        """Return (min_r, min_c, max_r, max_c) of all populated cells, or (0, 0, 0, 0) if empty."""
        populated = list(self.raw_cells.keys())
        if not populated:
            return (0, 0, 0, 0)
        min_r = min(r for r, c in populated)
        max_r = max(r for r, c in populated)
        min_c = min(c for r, c in populated)
        max_c = max(c for r, c in populated)
        return (min_r, min_c, max_r, max_c)

    # -------------------------------------------------------------------------
    # AST Transformation and Parsing
    # -------------------------------------------------------------------------

    def _eval_formula(self, expr: str, cur_r: int, cur_c: int) -> Any:
        """Parse formula expression and execute via AST."""
        cleaned_expr = expr.strip()
        if not cleaned_expr:
            return ""

        tree, err_code, *_ = self._compile_formula(cleaned_expr)
        if err_code is not None or tree is None:
            return err_code if err_code is not None else self.ERROR_VALUE

        result = self._eval_ast_node(tree.body, cur_r, cur_c)
        return "" if result is _BLANK else result

    def _build_cell_range(self, min_r: int, max_r: int, min_c: int, max_c: int) -> Any:
        if min_r < 0 or min_c < 0 or (max_r - min_r + 1) * (max_c - min_c + 1) > self.MAX_RANGE_CELLS:
            return self.ERROR_REF
        flat_vals = []
        matrix = []
        for r in range(min_r, max_r + 1):
            row_vals = []
            for c in range(min_c, max_c + 1):
                if (r, c) not in self.raw_cells:
                    v: Any = _BLANK
                else:
                    v = self.evaluate_cell(r, c)
                row_vals.append(v)
                flat_vals.append(v)
            matrix.append(row_vals)
        return CellRange(flat_vals, min_r, min_c, max_r, max_c, matrix)

    @staticmethod
    def _excel_compare(left: Any, right: Any, op: ast.cmpop) -> Any:
        """Excel-compliant comparison semantics handling blank cells, strings, numbers, and booleans."""
        l, r = left, right
        if l is _BLANK and r is _BLANK:
            l, r = 0.0, 0.0
        elif l is _BLANK:
            if isinstance(r, str):
                l = ""
            elif isinstance(r, bool):
                l = False
            else:
                l = 0.0
        elif r is _BLANK:
            if isinstance(l, str):
                r = ""
            elif isinstance(l, bool):
                r = False
            else:
                r = 0.0

        def _type_rank(val: Any) -> int:
            if isinstance(val, bool):
                return 2
            if isinstance(val, (int, float)):
                return 0
            return 1

        if isinstance(l, bool) and isinstance(r, bool):
            lv, rv = l, r
        elif isinstance(l, (int, float)) and not isinstance(l, bool) and isinstance(r, (int, float)) and not isinstance(r, bool):
            lv, rv = float(l), float(r)
        elif isinstance(l, str) and isinstance(r, str):
            lv, rv = l.lower(), r.lower()
        else:
            # Mixed types in Excel: only Eq/NotEq compare across types cleanly; inequality uses type rank (num < str < bool)
            if isinstance(op, ast.Eq):
                return False
            if isinstance(op, ast.NotEq):
                return True
            lv, rv = _type_rank(l), _type_rank(r)

        if isinstance(op, ast.Eq):
            return lv == rv
        if isinstance(op, ast.NotEq):
            return lv != rv
        if isinstance(op, ast.Lt):
            return lv < rv
        if isinstance(op, ast.LtE):
            return lv <= rv
        if isinstance(op, ast.Gt):
            return lv > rv
        if isinstance(op, ast.GtE):
            return lv >= rv
        return None

    def _eval_ast_node(self, node: ast.AST, cur_r: int, cur_c: int) -> Any:
        """Safely evaluate an AST node."""
        if isinstance(node, ast.Constant):
            return node.value

        elif isinstance(node, ast.Name):
            name_upper = node.id.upper()
            if name_upper in self._AST_ERROR_TOKENS:
                return self._AST_ERROR_TOKENS[name_upper]
            cell_pos = parse_cell_ref(node.id)
            if cell_pos is not None:
                if cell_pos not in self.raw_cells:
                    return _BLANK
                val = self.evaluate_cell(cell_pos[0], cell_pos[1])
                return val
            if name_upper == "TRUE":
                return True
            if name_upper == "FALSE":
                return False
            return self.ERROR_NAME

        elif isinstance(node, ast.BinOp):
            left = self._eval_ast_node(node.left, cur_r, cur_c)
            if isinstance(left, str) and left in self._ALL_ERRORS:
                return left
            right = self._eval_ast_node(node.right, cur_r, cur_c)
            if isinstance(right, str) and right in self._ALL_ERRORS:
                return right

            # Excel string concatenation operator (&)
            if isinstance(node.op, ast.BitAnd):
                l_str = "" if left is None or left is _BLANK else str(left)
                r_str = "" if right is None or right is _BLANK else str(right)
                return l_str + r_str

            l_num = self._to_scalar_number(left)
            r_num = self._to_scalar_number(right)
            if l_num is None or r_num is None:
                if isinstance(node.op, ast.Add):
                    ls = "" if left is _BLANK or left is None else str(left)
                    rs = "" if right is _BLANK or right is None else str(right)
                    return ls + rs
                return self.ERROR_VALUE

            res: Any = None
            try:
                if isinstance(node.op, ast.Add):
                    res = l_num + r_num
                elif isinstance(node.op, ast.Sub):
                    res = l_num - r_num
                elif isinstance(node.op, ast.Mult):
                    res = l_num * r_num
                elif isinstance(node.op, ast.Div):
                    if r_num == 0:
                        return self.ERROR_DIV_ZERO
                    res = l_num / r_num
                elif isinstance(node.op, ast.Pow):
                    return self._safe_pow(l_num, r_num)
                elif isinstance(node.op, ast.Mod):
                    if r_num == 0:
                        return self.ERROR_DIV_ZERO
                    res = l_num % r_num
            except ZeroDivisionError:
                return self.ERROR_DIV_ZERO
            except (OverflowError, ValueError):
                return self.ERROR_VALUE
            if res is None:
                return self.ERROR_VALUE
            if isinstance(res, float) and not math.isfinite(res):
                return self.ERROR_VALUE
            return res

        elif isinstance(node, ast.UnaryOp):
            operand = self._eval_ast_node(node.operand, cur_r, cur_c)
            if isinstance(operand, str) and operand in self._ALL_ERRORS:
                return operand
            if isinstance(node.op, ast.Not):
                return not self._is_truthy(operand)
            num = self._to_scalar_number(operand)
            if num is None:
                return self.ERROR_VALUE
            if isinstance(node.op, ast.USub):
                return -num
            elif isinstance(node.op, ast.UAdd):
                return num
            return self.ERROR_VALUE

        elif isinstance(node, ast.Compare):
            left = self._eval_ast_node(node.left, cur_r, cur_c)
            if isinstance(left, str) and left in self._ALL_ERRORS:
                return left
            for op, comparator in zip(node.ops, node.comparators):
                right = self._eval_ast_node(comparator, cur_r, cur_c)
                if isinstance(right, str) and right in self._ALL_ERRORS:
                    return right
                match = self._excel_compare(left, right, op)
                if match is None:
                    return self.ERROR_VALUE
                if not match:
                    return False
                left = right
            return True

        elif isinstance(node, ast.Call):
            func_name: Optional[str] = None
            if isinstance(node.func, ast.Name):
                func_name = node.func.id.upper()
            elif (
                isinstance(node.func, ast.Attribute)
                and isinstance(node.func.value, ast.Name)
                and node.func.value.id.upper() == "_XLFN"
            ):
                func_name = node.func.attr.upper()
            if func_name is not None:
                # Internal Range Constructors
                if func_name == "_RANGE_":
                    if len(node.args) < 2:
                        return self.ERROR_REF
                    r1_str = self._eval_ast_node(node.args[0], cur_r, cur_c)
                    r2_str = self._eval_ast_node(node.args[1], cur_r, cur_c)
                    p1 = parse_cell_ref(str(r1_str))
                    p2 = parse_cell_ref(str(r2_str))
                    if p1 is None or p2 is None:
                        return self.ERROR_REF
                    return self._build_cell_range(
                        min(p1[0], p2[0]), max(p1[0], p2[0]),
                        min(p1[1], p2[1]), max(p1[1], p2[1]),
                    )

                if func_name == "_COLRANGE_":
                    if len(node.args) < 2:
                        return self.ERROR_REF
                    c1_str = str(self._eval_ast_node(node.args[0], cur_r, cur_c))
                    c2_str = str(self._eval_ast_node(node.args[1], cur_r, cur_c))
                    try:
                        c1 = col_letter_to_index(c1_str)
                        c2 = col_letter_to_index(c2_str)
                    except Exception:
                        return self.ERROR_REF
                    min_c, max_c = min(c1, c2), max(c1, c2)
                    if min_c < 0 or max_c >= MAX_SHEET_COLS:
                        return self.ERROR_REF
                    max_r = max((r for (r, c) in self.raw_cells.keys() if min_c <= c <= max_c), default=0)
                    return self._build_cell_range(0, max_r, min_c, max_c)

                if func_name == "_ROWRANGE_":
                    if len(node.args) < 2:
                        return self.ERROR_REF
                    try:
                        r1 = int(self._eval_ast_node(node.args[0], cur_r, cur_c)) - 1
                        r2 = int(self._eval_ast_node(node.args[1], cur_r, cur_c)) - 1
                    except Exception:
                        return self.ERROR_REF
                    min_r, max_r = min(r1, r2), max(r1, r2)
                    if min_r < 0 or max_r >= MAX_SHEET_ROWS:
                        return self.ERROR_REF
                    max_c = max((c for (r, c) in self.raw_cells.keys() if min_r <= r <= max_r), default=0)
                    return self._build_cell_range(min_r, max_r, 0, max_c)

                if func_name == "_XSHEET_CELL_":
                    if len(node.args) < 2 or self._workbook_resolver is None:
                        return self.ERROR_REF
                    sheet_name = self._eval_ast_node(node.args[0], cur_r, cur_c)
                    if isinstance(sheet_name, str) and sheet_name in self._ALL_ERRORS:
                        return sheet_name
                    ref_str = self._eval_ast_node(node.args[1], cur_r, cur_c)
                    if isinstance(ref_str, str) and ref_str in self._ALL_ERRORS:
                        return ref_str
                    target_eng = self._workbook_resolver(str(sheet_name))
                    if target_eng is None:
                        return self.ERROR_REF
                    cell_pos = parse_cell_ref(str(ref_str))
                    if cell_pos is None:
                        return self.ERROR_REF
                    if cell_pos not in target_eng.raw_cells:
                        return _BLANK
                    return target_eng.evaluate_cell(cell_pos[0], cell_pos[1])

                if func_name == "_XSHEET_RANGE_":
                    if len(node.args) < 3 or self._workbook_resolver is None:
                        return self.ERROR_REF
                    sheet_name = self._eval_ast_node(node.args[0], cur_r, cur_c)
                    if isinstance(sheet_name, str) and sheet_name in self._ALL_ERRORS:
                        return sheet_name
                    r1_str = self._eval_ast_node(node.args[1], cur_r, cur_c)
                    r2_str = self._eval_ast_node(node.args[2], cur_r, cur_c)
                    target_eng = self._workbook_resolver(str(sheet_name))
                    if target_eng is None:
                        return self.ERROR_REF
                    p1 = parse_cell_ref(str(r1_str))
                    p2 = parse_cell_ref(str(r2_str))
                    if p1 is None or p2 is None:
                        return self.ERROR_REF
                    return target_eng._build_cell_range(
                        min(p1[0], p2[0]), max(p1[0], p2[0]),
                        min(p1[1], p2[1]), max(p1[1], p2[1]),
                    )

                if func_name == "_XSHEET_COLRANGE_":
                    if len(node.args) < 3 or self._workbook_resolver is None:
                        return self.ERROR_REF
                    sheet_name = self._eval_ast_node(node.args[0], cur_r, cur_c)
                    if isinstance(sheet_name, str) and sheet_name in self._ALL_ERRORS:
                        return sheet_name
                    c1_str = str(self._eval_ast_node(node.args[1], cur_r, cur_c))
                    c2_str = str(self._eval_ast_node(node.args[2], cur_r, cur_c))
                    target_eng = self._workbook_resolver(str(sheet_name))
                    if target_eng is None:
                        return self.ERROR_REF
                    try:
                        c1 = col_letter_to_index(c1_str)
                        c2 = col_letter_to_index(c2_str)
                    except Exception:
                        return self.ERROR_REF
                    min_c, max_c = min(c1, c2), max(c1, c2)
                    if min_c < 0 or max_c >= MAX_SHEET_COLS:
                        return self.ERROR_REF
                    max_r = max((r for (r, c) in target_eng.raw_cells.keys() if min_c <= c <= max_c), default=0)
                    return target_eng._build_cell_range(0, max_r, min_c, max_c)

                if func_name == "_XSHEET_ROWRANGE_":
                    if len(node.args) < 3 or self._workbook_resolver is None:
                        return self.ERROR_REF
                    sheet_name = self._eval_ast_node(node.args[0], cur_r, cur_c)
                    if isinstance(sheet_name, str) and sheet_name in self._ALL_ERRORS:
                        return sheet_name
                    try:
                        r1 = int(self._eval_ast_node(node.args[1], cur_r, cur_c)) - 1
                        r2 = int(self._eval_ast_node(node.args[2], cur_r, cur_c)) - 1
                    except Exception:
                        return self.ERROR_REF
                    target_eng = self._workbook_resolver(str(sheet_name))
                    if target_eng is None:
                        return self.ERROR_REF
                    min_r, max_r = min(r1, r2), max(r1, r2)
                    if min_r < 0 or max_r >= MAX_SHEET_ROWS:
                        return self.ERROR_REF
                    max_c = max((c for (r, c) in target_eng.raw_cells.keys() if min_r <= r <= max_r), default=0)
                    return target_eng._build_cell_range(min_r, max_r, 0, max_c)

                # Short-circuit control flow & type inspection functions
                if func_name == "IF":
                    if len(node.args) < 2:
                        return self.ERROR_VALUE
                    cond_val = self._eval_ast_node(node.args[0], cur_r, cur_c)
                    if isinstance(cond_val, str) and cond_val in self._ALL_ERRORS:
                        return cond_val
                    if self._is_truthy(cond_val):
                        res = self._eval_ast_node(node.args[1], cur_r, cur_c)
                    elif len(node.args) >= 3:
                        res = self._eval_ast_node(node.args[2], cur_r, cur_c)
                    else:
                        return False
                    return "" if res is _BLANK else res

                if func_name == "IFERROR":
                    if len(node.args) < 2:
                        return self.ERROR_VALUE
                    primary = self._eval_ast_node(node.args[0], cur_r, cur_c)
                    if isinstance(primary, str) and primary in self._ALL_ERRORS:
                        fallback = self._eval_ast_node(node.args[1], cur_r, cur_c)
                        return "" if fallback is _BLANK else fallback
                    return "" if primary is _BLANK else primary

                if func_name == "IFNA":
                    if len(node.args) < 2:
                        return self.ERROR_VALUE
                    primary = self._eval_ast_node(node.args[0], cur_r, cur_c)
                    if primary == self.ERROR_NA:
                        fallback = self._eval_ast_node(node.args[1], cur_r, cur_c)
                        return "" if fallback is _BLANK else fallback
                    return "" if primary is _BLANK else primary

                if func_name == "ISBLANK":
                    if not node.args:
                        return self.ERROR_VALUE
                    val = self._eval_ast_node(node.args[0], cur_r, cur_c)
                    return val is _BLANK

                if func_name == "ISERROR":
                    if not node.args:
                        return self.ERROR_VALUE
                    val = self._eval_ast_node(node.args[0], cur_r, cur_c)
                    return isinstance(val, str) and val in self._ALL_ERRORS

                if func_name == "ISNA":
                    if not node.args:
                        return self.ERROR_VALUE
                    val = self._eval_ast_node(node.args[0], cur_r, cur_c)
                    return val == self.ERROR_NA

                if func_name == "ISNUMBER":
                    if not node.args:
                        return self.ERROR_VALUE
                    val = self._eval_ast_node(node.args[0], cur_r, cur_c)
                    return isinstance(val, (int, float)) and not isinstance(val, bool)

                if func_name == "ISTEXT":
                    if not node.args:
                        return self.ERROR_VALUE
                    val = self._eval_ast_node(node.args[0], cur_r, cur_c)
                    return isinstance(val, str) and val not in self._ALL_ERRORS

                if func_name in ("AND", "OR"):
                    if not node.args:
                        return self.ERROR_VALUE
                    is_and = (func_name == "AND")
                    saw_value = False
                    for arg in node.args:
                        val = self._eval_ast_node(arg, cur_r, cur_c)
                        if isinstance(val, str) and val in self._ALL_ERRORS:
                            return val
                        items = val if isinstance(val, CellRange) else [val]
                        for item in items:
                            if isinstance(item, str) and item in self._ALL_ERRORS:
                                return item
                            if item is _BLANK or item == "":
                                continue
                            saw_value = True
                            truthy = self._is_truthy(item)
                            if is_and and not truthy:
                                return False
                            if (not is_and) and truthy:
                                return True
                    return saw_value if is_and else False

                if func_name == "IFS":
                    if len(node.args) < 2 or len(node.args) % 2 != 0:
                        return self.ERROR_VALUE
                    for idx in range(0, len(node.args), 2):
                        cond_val = self._eval_ast_node(node.args[idx], cur_r, cur_c)
                        if isinstance(cond_val, str) and cond_val in self._ALL_ERRORS:
                            return cond_val
                        if self._is_truthy(cond_val):
                            res = self._eval_ast_node(node.args[idx + 1], cur_r, cur_c)
                            return "" if res is _BLANK else res
                    return self.ERROR_NA

                if func_name == "SWITCH":
                    if len(node.args) < 3:
                        return self.ERROR_VALUE
                    target_val = self._eval_ast_node(node.args[0], cur_r, cur_c)
                    if isinstance(target_val, str) and target_val in self._ALL_ERRORS:
                        return target_val
                    rest_args = node.args[1:]
                    idx = 0
                    while idx + 1 < len(rest_args):
                        cand_val = self._eval_ast_node(rest_args[idx], cur_r, cur_c)
                        if isinstance(cand_val, str) and cand_val in self._ALL_ERRORS:
                            return cand_val
                        if self._values_equal_excel(target_val, cand_val, allow_wildcards=False):
                            res = self._eval_ast_node(rest_args[idx + 1], cur_r, cur_c)
                            return "" if res is _BLANK else res
                        idx += 2
                    if len(rest_args) % 2 == 1:
                        res = self._eval_ast_node(rest_args[-1], cur_r, cur_c)
                        return "" if res is _BLANK else res
                    return self.ERROR_NA

                if func_name in ("ROW", "COLUMN"):
                    if not node.args:
                        return (cur_r + 1) if func_name == "ROW" else (cur_c + 1)
                    if len(node.args) > 1:
                        return self.ERROR_VALUE
                    arg0 = node.args[0]
                    if isinstance(arg0, ast.Name):
                        pos = parse_cell_ref(arg0.id)
                        if pos is not None:
                            return (pos[0] + 1) if func_name == "ROW" else (pos[1] + 1)
                        return self.ERROR_VALUE
                    if (
                        isinstance(arg0, ast.Call)
                        and isinstance(arg0.func, ast.Name)
                        and arg0.func.id.upper() == "_XSHEET_CELL_"
                        and len(arg0.args) >= 2
                    ):
                        ref_str = self._eval_ast_node(arg0.args[1], cur_r, cur_c)
                        if isinstance(ref_str, str) and ref_str in self._ALL_ERRORS:
                            return ref_str
                        pos = parse_cell_ref(str(ref_str))
                        if pos is not None:
                            return (pos[0] + 1) if func_name == "ROW" else (pos[1] + 1)
                        return self.ERROR_REF
                    val = self._eval_ast_node(arg0, cur_r, cur_c)
                    if isinstance(val, str) and val in self._ALL_ERRORS:
                        return val
                    if isinstance(val, CellRange):
                        return (val.r1 + 1) if func_name == "ROW" else (val.c1 + 1)
                    return self.ERROR_VALUE

                # Standard Eager Functions
                raw_args = [self._eval_ast_node(arg, cur_r, cur_c) for arg in node.args]
                for arg_val in raw_args:
                    if isinstance(arg_val, str) and arg_val in self._ALL_ERRORS:
                        return arg_val
                eval_args = [("" if a is _BLANK else a) for a in raw_args]

                if func_name in self.functions:
                    try:
                        return self.functions[func_name](*eval_args)
                    except Exception:
                        return self.ERROR_GENERIC
                return self.ERROR_NAME

            return self.ERROR_NAME

        return self.ERROR_VALUE


# =============================================================================
# Virtualized 2D Canvas Grid Widget
# =============================================================================

class SpreadsheetGrid(_TK_CANVAS_BASE):
    """High-performance virtualized 2D canvas grid with Royal Purple accents."""

    DEFAULT_COL_WIDTH = 88
    DEFAULT_ROW_HEIGHT = 24
    HEADER_ROW_HEIGHT = 26
    HEADER_COL_WIDTH = 48
    MIN_ROWS = 100
    MIN_COLS = 26

    FORMULA_CATALOG: List[Tuple[str, str, str]] = [
        ("SUM", "SUM(range_or_vals...)", "Add all numeric values in range or arguments."),
        ("AVERAGE", "AVERAGE(range_or_vals...)", "Compute arithmetic mean of numeric values."),
        ("AVG", "AVG(range_or_vals...)", "Alias for AVERAGE."),
        ("AVERAGEIF", "AVERAGEIF(criteria_range, criteria, [avg_range])", "Average cells meeting a condition."),
        ("COUNT", "COUNT(range_or_vals...)", "Count cells containing numbers."),
        ("COUNTA", "COUNTA(range_or_vals...)", "Count non-empty cells."),
        ("COUNTIF", "COUNTIF(criteria_range, criteria)", "Count cells matching a condition."),
        ("SUMIF", "SUMIF(criteria_range, criteria, [sum_range])", "Sum cells meeting a condition."),
        ("MIN", "MIN(range_or_vals...)", "Return smallest numeric value."),
        ("MAX", "MAX(range_or_vals...)", "Return largest numeric value."),
        ("ROUND", "ROUND(val, [digits])", "Round value to specified decimal places."),
        ("ROUNDUP", "ROUNDUP(val, [digits])", "Round value away from zero."),
        ("ROUNDDOWN", "ROUNDDOWN(val, [digits])", "Round value toward zero."),
        ("ABS", "ABS(val)", "Return absolute value."),
        ("SQRT", "SQRT(val)", "Return square root."),
        ("POWER", "POWER(base, exponent)", "Raise base to exponent."),
        ("MOD", "MOD(x, y)", "Return remainder of x divided by y."),
        ("INT", "INT(val)", "Truncate to integer."),
        ("PRODUCT", "PRODUCT(range_or_vals...)", "Multiply all numeric values."),
        ("MEDIAN", "MEDIAN(range_or_vals...)", "Return median value."),
        ("STDEV", "STDEV(range_or_vals...)", "Compute sample standard deviation."),
        ("VAR", "VAR(range_or_vals...)", "Compute sample variance."),
        ("IF", "IF(condition, true_val, [false_val])", "Conditional evaluation."),
        ("IFERROR", "IFERROR(val, fallback_val)", "Return fallback if formula errors."),
        ("IFNA", "IFNA(val, fallback_val)", "Return fallback only if value is #N/A."),
        ("ISBLANK", "ISBLANK(val)", "Return True if referenced cell is empty."),
        ("ISERROR", "ISERROR(val)", "Return True if value is any formula error."),
        ("ISNA", "ISNA(val)", "Return True if value is #N/A."),
        ("ISNUMBER", "ISNUMBER(val)", "Return True if value is numeric."),
        ("ISTEXT", "ISTEXT(val)", "Return True if value is text."),
        ("SUMIFS", "SUMIFS(sum_range, crit_range1, crit1, ...)", "Sum cells matching multiple criteria."),
        ("COUNTIFS", "COUNTIFS(crit_range1, crit1, ...)", "Count cells matching multiple criteria."),
        ("AND", "AND(cond1, cond2, ...)", "Return True if all arguments are truthy."),
        ("OR", "OR(cond1, cond2, ...)", "Return True if any argument is truthy."),
        ("NOT", "NOT(val)", "Invert boolean value."),
        ("VLOOKUP", "VLOOKUP(lookup_val, range, col_idx, [approx])", "Vertical lookup by leftmost column."),
        ("XLOOKUP", "XLOOKUP(lookup_val, lookup_arr, return_arr, [if_not_found], [match_mode], [search_mode])", "Modern flexible lookup across columns or rows."),
        ("INDEX", "INDEX(range, row_num, [col_num])", "Return value at row/col offset in range."),
        ("MATCH", "MATCH(lookup_val, range, [match_type])", "Return 1-based position of match in range."),
        ("LEN", "LEN(text)", "Return character length of text."),
        ("UPPER", "UPPER(text)", "Convert text to uppercase."),
        ("LOWER", "LOWER(text)", "Convert text to lowercase."),
        ("TRIM", "TRIM(text)", "Strip leading/trailing whitespace."),
        ("LEFT", "LEFT(text, [n])", "Return leftmost n characters."),
        ("RIGHT", "RIGHT(text, [n])", "Return rightmost n characters."),
        ("MID", "MID(text, start_num, num_chars)", "Extract substring starting at 1-based index."),
        ("FIND", "FIND(find_text, within_text, [start_num])", "Case-sensitive 1-based position search."),
        ("SUBSTITUTE", "SUBSTITUTE(text, old_text, new_text, [instance])", "Replace matching text occurrences."),
        ("CONCAT", "CONCAT(val1, val2, ...)", "Join values into a single string."),
        ("CONCATENATE", "CONCATENATE(val1, val2, ...)", "Join values into a single string."),
        ("SPARKLINE", "SPARKLINE(range)", "Render Unicode bar sparkline chart."),
    ]

    def __init__(self, parent, engine: FormulaEngine, on_cell_select: Optional[Callable] = None,
                 on_modified: Optional[Callable] = None, theme: Optional[Dict] = None):
        super().__init__(parent, bg="#ffffff", highlightthickness=0, xscrollincrement=20, yscrollincrement=24)
        self.parent = parent
        self.engine = engine
        self.on_cell_select_cb = on_cell_select
        self.on_modified_cb = on_modified
        self.theme = theme or {}

        # Sizing and Dimensions
        self.col_widths: Dict[int, int] = {}
        self.row_heights: Dict[int, int] = {}
        self.total_rows = self.MIN_ROWS
        self.total_cols = self.MIN_COLS

        # Selection state: (row, col)
        self.active_cell = (0, 0)
        self.sel_start = (0, 0)
        self.sel_end = (0, 0)
        self.is_selecting = False
        self.select_mode = "cell"  # "cell" | "col" | "row"

        # Undo/Redo Stacks
        self._undo_stack: List[Dict[str, Any]] = []
        self._redo_stack: List[Dict[str, Any]] = []
        self._copied_source_origin: Optional[Tuple[int, int]] = None
        self._copied_tsv: Optional[str] = None

        # Inline Cell Editor Widget (Overlay Entry or Text)
        self.editor_entry: Optional[Union[ttk.Entry, tk.Text]] = None
        self.is_editing = False

        # Resizing column and row dividers
        self.resizing_col: Optional[int] = None
        self.resize_start_x = 0
        self.resize_start_w = 0
        self.resizing_row: Optional[int] = None
        self.resize_start_y = 0
        self.resize_start_h = 0

        # Colors & Styling
        self._accent_color = self.theme.get("accent_purple", "#5b21b6")
        self._grid_line_color = "#e2e8f0"
        self._header_bg = "#f3effa"
        self._header_fg = "#475569"
        self._header_active_bg = "#ede9fe"
        self._header_active_fg = "#5b21b6"
        self._selection_bg = "#f5f3ff"
        self._selection_border = "#7c3aed"

        # Zoom scaling factor (1.0 = 100%)
        self.zoom_factor: float = 1.0

        # Prefix sums coordinate caches for O(1) lookups
        self._col_offsets: List[int] = []
        self._row_offsets: List[int] = []

        # Font cache for high-speed measurement
        self._font_cache: Dict[Tuple[str, int, str, str, int], tkfont.Font] = {}

        # Viewport position tracking for fast-path selection redraw
        self._last_vx0: Optional[float] = None
        self._last_vy0: Optional[float] = None

        # Point-and-click formula referencing state
        self.is_dragging_ref = False
        self.ref_start_cell: Optional[Tuple[int, int]] = None
        self._ref_token_start_idx: Optional[int] = None

        # Fill-handle dragging state
        self.is_dragging_fill = False
        self._fill_drag_moved = False
        self.fill_start_range: Optional[Tuple[Tuple[int, int], Tuple[int, int]]] = None
        self.fill_current_cell: Optional[Tuple[int, int]] = None

        # Cell Hover Inspector Tooltip
        self._hover_after_id = None
        self._hover_tip_window = None
        self._hover_cell: Optional[Tuple[int, int]] = None

        # Freeze Top Row (Row 1 pinned header)
        self.freeze_top_row: bool = False

        # Re-entrancy guard & buffered scroll tracking
        self._is_redrawing: bool = False
        self._rendered_cell_bounds: Optional[Tuple[int, int, int, int]] = None

        # Edge drag auto-scroll state
        self._auto_scroll_after_id = None
        self._last_drag_xy: Optional[Tuple[int, int]] = None

        # Formula autocomplete & inline editor dynamic sizing
        self._formula_ac_window: Optional[tk.Toplevel] = None
        self._formula_ac_matches: List[Tuple[str, str, str]] = []
        self._editor_base_size: Tuple[int, int] = (self.DEFAULT_COL_WIDTH, self.DEFAULT_ROW_HEIGHT)

        # Optional reference to parent SpreadsheetTab
        self.tab = None

        self._setup_bindings()
        self.recompute_bounds()

    @property
    def tab_owner(self):
        """Resolve owner SpreadsheetTab instance if attached."""
        return getattr(self, "tab", None) or getattr(self, "parent", None)

    # -------------------------------------------------------------------------
    # Layout & Metrics Calculations (O(1) Cached)
    # -------------------------------------------------------------------------

    def _get_font(
        self,
        family: str,
        size: int,
        weight: str = "normal",
        slant: str = "roman",
        underline: int = 0,
    ) -> "tkfont.Font":
        key = (family, size, weight, slant, int(bool(underline)))
        if key not in self._font_cache:
            self._font_cache[key] = tkfont.Font(
                family=family, size=size, weight=weight, slant=slant, underline=bool(underline)
            )
        return self._font_cache[key]

    def _update_coordinate_cache(self):
        """Update prefix sums for fast O(1) coordinate lookups."""
        col_offsets = [0]
        cur_x = 0
        for c in range(self.total_cols + 50):
            cur_x += self.get_col_width(c)
            col_offsets.append(cur_x)
        self._col_offsets = col_offsets

        row_offsets = [0]
        cur_y = 0
        for r in range(self.total_rows + 50):
            cur_y += self.get_row_height(r)
            row_offsets.append(cur_y)
        self._row_offsets = row_offsets

    @property
    def header_row_height(self) -> int:
        return max(18, int(self.HEADER_ROW_HEIGHT * self.zoom_factor))

    @property
    def header_col_width(self) -> int:
        return max(32, int(self.HEADER_COL_WIDTH * self.zoom_factor))

    def get_col_width(self, col: int) -> int:
        base = self.col_widths.get(col, self.DEFAULT_COL_WIDTH)
        return max(24, int(base * self.zoom_factor))

    def set_col_width(self, col: int, width: int):
        self.col_widths[col] = max(30, int(width / self.zoom_factor))
        self.recompute_bounds()
        self.redraw()

    def get_row_height(self, row: int) -> int:
        if row in self.row_heights:
            return max(16, int(self.row_heights[row] * self.zoom_factor))
        base_h = self.DEFAULT_ROW_HEIGHT
        default_wrap = getattr(self.tab_owner, "default_wrap", False)

        # Dynamic expansion for wrapped cells (including sheet-wide default_wrap)
        max_req_h = base_h
        for (r, c), raw in self.engine.raw_cells.items():
            if r != row or not raw:
                continue
            st = self.engine.cell_styles.get((r, c), {})
            if default_wrap or st.get("wrap", False):
                w = self.get_col_width(c)
                val = self.engine.get_value(r, c)
                txt = str(val) if (val != "" and val is not None) else str(raw)
                if txt:
                    font_obj = self._get_font("Segoe UI", max(7, min(24, int(9 * self.zoom_factor))), "normal")
                    avail_w = max(24, w - 12)
                    lines_count = 0
                    for para in txt.split("\n"):
                        p_w = font_obj.measure(para)
                        lines_count += max(1, math.ceil(p_w / avail_w))
                    line_h = font_obj.metrics("linespace")
                    req_h = max(base_h, lines_count * line_h + 8)
                    if req_h > max_req_h:
                        max_req_h = min(320, req_h)
        return max(16, int(max_req_h * self.zoom_factor if max_req_h == base_h else max_req_h))

    def set_row_height(self, row: int, height: int):
        self.row_heights[row] = max(16, int(height / self.zoom_factor))
        self.recompute_bounds()
        self.redraw()

    def col_to_x(self, target_col: int) -> int:
        """Return canvas x coordinate of left edge of target_col in O(1)."""
        if not self._col_offsets:
            self._update_coordinate_cache()
        if 0 <= target_col < len(self._col_offsets):
            return self.header_col_width + self._col_offsets[target_col]
        return self.header_col_width + self._col_offsets[-1] + (target_col - len(self._col_offsets) + 1) * self.DEFAULT_COL_WIDTH

    def row_to_y(self, target_row: int) -> int:
        """Return canvas y coordinate of top edge of target_row in O(1)."""
        if not self._row_offsets:
            self._update_coordinate_cache()
        if 0 <= target_row < len(self._row_offsets):
            return self.header_row_height + self._row_offsets[target_row]
        return self.header_row_height + self._row_offsets[-1] + (target_row - len(self._row_offsets) + 1) * self.DEFAULT_ROW_HEIGHT

    def x_to_col(self, x: int) -> int:
        """Convert canvas x coordinate to column index in O(log N)."""
        if x < self.header_col_width:
            return -1
        if not self._col_offsets:
            self._update_coordinate_cache()
        rel_x = x - self.header_col_width
        idx = bisect.bisect_right(self._col_offsets, rel_x) - 1
        return max(0, min(self.total_cols - 1, idx))

    def y_to_row(self, y: int) -> int:
        """Convert canvas y coordinate to row index in O(log N)."""
        if y < self.header_row_height:
            return -1
        if not self._row_offsets:
            self._update_coordinate_cache()
        rel_y = y - self.header_row_height
        idx = bisect.bisect_right(self._row_offsets, rel_y) - 1
        return max(0, min(self.total_rows - 1, idx))

    def canvas_y_to_row(self, cy: float) -> int:
        """Convert canvas y coordinate to row index, taking frozen top row into account."""
        vy0 = self.canvasy(0)
        if cy < vy0 + self.header_row_height:
            return -1
        if self.freeze_top_row and vy0 > 0 and cy < vy0 + self.header_row_height + self.get_row_height(0):
            return 0
        return self.y_to_row(int(cy))

    def _check_and_redraw_if_moved(self):
        """Redraw virtualized viewport (or reposition headers if within buffer) when scrolled."""
        if self._is_redrawing:
            return
        vx0 = self.canvasx(0)
        vy0 = self.canvasy(0)
        if (
            self._last_vx0 is None
            or self._last_vy0 is None
            or abs(vx0 - self._last_vx0) > 0.5
            or abs(vy0 - self._last_vy0) > 0.5
        ):
            vw = max(600, self.winfo_width())
            vh = max(400, self.winfo_height())
            vx1 = vx0 + vw
            vy1 = vy0 + vh
            if self._rendered_cell_bounds is not None:
                r_c0, r_c1, r_r0, r_r1 = self._rendered_cell_bounds
                vis_c0 = max(0, self.x_to_col(int(vx0)))
                vis_c1 = min(self.total_cols - 1, self.x_to_col(int(vx1)) + 1)
                vis_r0 = max(0, self.y_to_row(int(vy0)))
                vis_r1 = min(self.total_rows - 1, self.y_to_row(int(vy1)) + 1)
                if vis_c0 >= r_c0 and vis_c1 <= r_c1 and vis_r0 >= r_r0 and vis_r1 <= r_r1:
                    self._is_redrawing = True
                    try:
                        self._last_vx0 = vx0
                        self._last_vy0 = vy0
                        if self.freeze_top_row and min(self.sel_start[0], self.sel_end[0]) == 0:
                            self._draw_selection_layers(r_c0, r_c1, r_r0, r_r1)
                        self._draw_floating_headers_and_corner(vx0, vy0, vx1, vy1, r_c0, r_c1, r_r0, r_r1)
                        if self.is_editing and self.editor_entry:
                            self._refresh_editing_overlays()
                    finally:
                        self._is_redrawing = False
                    return
            self.redraw()

    def xview(self, *args):
        """Override canvas xview to guarantee virtualized viewport redraw."""
        res = super().xview(*args)
        if args:
            self._check_and_redraw_if_moved()
        return res

    def yview(self, *args):
        """Override canvas yview to guarantee virtualized viewport redraw."""
        res = super().yview(*args)
        if args:
            self._check_and_redraw_if_moved()
        return res

    def xview_scroll(self, number: int, what: str):
        """Scroll horizontally and guarantee virtualized viewport redraw."""
        res = super().xview_scroll(number, what)
        self._check_and_redraw_if_moved()
        return res

    def yview_scroll(self, number: int, what: str):
        """Scroll vertically and guarantee virtualized viewport redraw."""
        res = super().yview_scroll(number, what)
        self._check_and_redraw_if_moved()
        return res

    def xview_moveto(self, fraction: float):
        """Move horizontal scroll to fraction and guarantee virtualized viewport redraw."""
        res = super().xview_moveto(fraction)
        self._check_and_redraw_if_moved()
        return res

    def yview_moveto(self, fraction: float):
        """Move vertical scroll to fraction and guarantee virtualized viewport redraw."""
        res = super().yview_moveto(fraction)
        self._check_and_redraw_if_moved()
        return res

    def recompute_bounds(self):
        """Update canvas scrollable bounding box and coordinate cache."""
        max_r = self.MIN_ROWS
        max_c = self.MIN_COLS
        for r, c in self.engine.raw_cells.keys():
            if r + 10 > max_r:
                max_r = r + 10
            if c + 5 > max_c:
                max_c = c + 5

        self.total_rows = max(max_r, self.total_rows)
        self.total_cols = max(max_c, self.total_cols)
        self._update_coordinate_cache()

        total_w = self.col_to_x(self.total_cols) + 100
        total_h = self.row_to_y(self.total_rows) + 100
        self.config(scrollregion=(0, 0, total_w, total_h))
        self._rendered_cell_bounds = None

    # -------------------------------------------------------------------------
    # Virtualized Canvas Rendering & Fast-Path Selection Layer
    # -------------------------------------------------------------------------

    def redraw(self):
        """Full virtualized render of cells, headers, grid lines, selection, and frozen row."""
        if self._is_redrawing:
            return
        self._is_redrawing = True
        try:
            self._do_redraw()
        finally:
            self._is_redrawing = False

    def _do_redraw(self):
        if self.is_editing and self.find_withtag("editor_win"):
            self.delete(
                "grid", "cell_text", "cell_bg", "frozen_row", "frozen_hdr",
                "header_row", "header_col", "corner", "sel_overlay",
                "hdr_overlay", "formula_ref_hl"
            )
        else:
            self.delete("all")
        vx0 = self.canvasx(0)
        vy0 = self.canvasy(0)
        vw = max(600, self.winfo_width())
        vh = max(400, self.winfo_height())
        vx1 = vx0 + vw
        vy1 = vy0 + vh

        self._last_vx0 = vx0
        self._last_vy0 = vy0

        start_col = max(0, self.x_to_col(int(vx0)) - 4)
        end_col = min(self.total_cols - 1, self.x_to_col(int(vx1)) + 4)
        start_row = max(0, self.y_to_row(int(vy0)) - 6)
        end_row = min(self.total_rows - 1, self.y_to_row(int(vy1)) + 6)
        self._rendered_cell_bounds = (start_col, end_col, start_row, end_row)

        f_size = max(7, min(24, int(9 * self.zoom_factor)))
        default_wrap = getattr(self.tab_owner, "default_wrap", False)

        # 1. Draw Cell Fill, Grid Lines & Content
        for r in range(start_row, end_row + 1):
            y = self.row_to_y(r)
            h = self.get_row_height(r)
            for c in range(start_col, end_col + 1):
                x = self.col_to_x(c)
                w = self.get_col_width(c)

                st = self.engine.cell_styles.get((r, c), {})
                bg_hex = _normalize_hex_color(st.get("bg"))
                if bg_hex:
                    self.create_rectangle(
                        x, y, x + w, y + h,
                        outline="", fill=bg_hex, tags="cell_bg"
                    )

                # Cell grid border
                self.create_rectangle(
                    x, y, x + w, y + h,
                    outline=self._grid_line_color, fill="", tags="grid"
                )

                # Cell Value Display
                val = self.engine.get_value(r, c)
                if val != "" and val is not None:
                    txt = self._format_display_value(val, r, c)
                    align = st.get("align", "auto")
                    is_bold = bool(st.get("bold", False))
                    is_italic = bool(st.get("italic", False))
                    is_underline = bool(st.get("underline", False))
                    is_wrap = st.get("wrap", False) or default_wrap

                    f_family = "Segoe UI"
                    f_weight = "bold" if is_bold else "normal"
                    f_slant = "italic" if is_italic else "roman"
                    font_obj = self._get_font(f_family, f_size, f_weight, f_slant, int(is_underline))

                    if isinstance(val, str) and val in FormulaEngine._ALL_ERRORS:
                        fg_color = "#dc2626"
                    else:
                        fg_color = _normalize_hex_color(st.get("fg")) or "#000000"

                    if is_wrap:
                        # Multi-line word wrapped cell
                        avail_w = max(20, w - 10)
                        if align == "right" or (align == "auto" and isinstance(val, (int, float)) and not isinstance(val, bool)):
                            tx = x + w - 6
                            anchor = "ne"
                        elif align == "center":
                            tx = x + w // 2
                            anchor = "n"
                        else:
                            tx = x + 6
                            anchor = "nw"
                        self.create_text(
                            tx, y + 4, text=txt, anchor=anchor,
                            font=font_obj, fill=fg_color, width=avail_w, tags="cell_text"
                        )
                    else:
                        # Single-line mode: smart empty-neighbor overflow & clean ellipsis truncation
                        single_line_txt = txt.replace("\r\n", " ").replace("\n", " ")

                        if align == "right" or (align == "auto" and isinstance(val, (int, float)) and not isinstance(val, bool)):
                            tx = x + w - 6
                            anchor = "e"
                            avail_px = max(10, w - 10)
                        elif align == "center":
                            tx = x + w // 2
                            anchor = "center"
                            avail_px = max(10, w - 10)
                        else:
                            tx = x + 6
                            anchor = "w"
                            avail_px = max(10, w - 10)
                            # Scan right neighbors for clean Excel-style overflow across empty cells
                            next_c = c + 1
                            while next_c < self.total_cols:
                                n_raw = self.engine.get_raw(r, next_c)
                                if n_raw != "" and n_raw is not None:
                                    break
                                avail_px += self.get_col_width(next_c)
                                next_c += 1

                        # Truncate on single line if text exceeds available pixel span
                        full_px = font_obj.measure(single_line_txt)
                        if full_px <= avail_px:
                            disp_txt = single_line_txt
                        else:
                            low = 1
                            high = len(single_line_txt)
                            best = ""
                            while low <= high:
                                mid = (low + high) // 2
                                candidate = single_line_txt[:mid] + "…"
                                if font_obj.measure(candidate) <= avail_px:
                                    best = candidate
                                    low = mid + 1
                                else:
                                    high = mid - 1
                            disp_txt = best if best else single_line_txt[:1]

                        # Never pass width= to create_text when wrap is False
                        self.create_text(
                            tx, y + h // 2, text=disp_txt, anchor=anchor,
                            font=font_obj, fill=fg_color, tags="cell_text"
                        )

        # Enforce strict base layer z-order: cell_bg < grid < cell_text
        if self.find_withtag("cell_bg") and self.find_withtag("grid"):
            self.tag_lower("cell_bg", "grid")
        if self.find_withtag("cell_text") and self.find_withtag("grid"):
            self.tag_raise("cell_text", "grid")

        # 2. Selection Layers & Floating Headers / Frozen Row / Corner Box
        self._draw_selection_layers(start_col, end_col, start_row, end_row)
        self._draw_floating_headers_and_corner(vx0, vy0, vx1, vy1, start_col, end_col, start_row, end_row)
        if self.is_editing and self.editor_entry:
            self._refresh_editing_overlays()

    def _draw_floating_headers_and_corner(
        self,
        vx0: float,
        vy0: float,
        vx1: float,
        vy1: float,
        start_col: int,
        end_col: int,
        start_row: int,
        end_row: int,
    ):
        """Render or reposition floating column/row headers, frozen top row, corner, and header highlights."""
        self.delete("frozen_row", "frozen_hdr", "header_row", "header_col", "corner", "hdr_overlay")
        f_size = max(7, min(24, int(9 * self.zoom_factor)))

        # Freeze Top Row (Pinned Header Row 1)
        if self.freeze_top_row:
            if vy0 > 0:
                frozen_y0 = vy0 + self.header_row_height
                frozen_h = self.get_row_height(0)
                frozen_y1 = frozen_y0 + frozen_h

                self.create_rectangle(
                    vx0, frozen_y0, vx1, frozen_y1,
                    fill="#fcfaff", outline="", tags="frozen_row"
                )
                for c in range(start_col, end_col + 1):
                    x = self.col_to_x(c)
                    w = self.get_col_width(c)
                    st = self.engine.cell_styles.get((0, c), {})
                    bg_hex = _normalize_hex_color(st.get("bg")) or "#fcfaff"
                    self.create_rectangle(
                        x, frozen_y0, x + w, frozen_y1,
                        outline=self._grid_line_color, fill=bg_hex, tags="frozen_row"
                    )
                    val = self.engine.get_value(0, c)
                    if val != "" and val is not None:
                        txt = self._format_display_value(val, 0, c)
                        align = st.get("align", "auto")
                        is_bold = st.get("bold", True)
                        is_italic = bool(st.get("italic", False))
                        is_underline = bool(st.get("underline", False))
                        f_obj = self._get_font(
                            "Segoe UI", f_size,
                            "bold" if is_bold else "normal",
                            "italic" if is_italic else "roman",
                            int(is_underline),
                        )
                        fg_col = "#dc2626" if (isinstance(val, str) and val in FormulaEngine._ALL_ERRORS) else (_normalize_hex_color(st.get("fg")) or "#1e1b4b")
                        single_txt = txt.replace("\r\n", " ").replace("\n", " ")
                        avail_px = max(10, w - 10)
                        if f_obj.measure(single_txt) <= avail_px:
                            disp_txt = single_txt
                        else:
                            low, high, best = 1, len(single_txt), ""
                            while low <= high:
                                mid = (low + high) // 2
                                candidate = single_txt[:mid] + "…"
                                if f_obj.measure(candidate) <= avail_px:
                                    best = candidate
                                    low = mid + 1
                                else:
                                    high = mid - 1
                            disp_txt = best if best else single_txt[:1]
                        if align == "right" or (align == "auto" and isinstance(val, (int, float)) and not isinstance(val, bool)):
                            tx = x + w - 6
                            anchor = "e"
                        elif align == "center":
                            tx = x + w // 2
                            anchor = "center"
                        else:
                            tx = x + 6
                            anchor = "w"
                        self.create_text(
                            tx, frozen_y0 + frozen_h // 2,
                            text=disp_txt, anchor=anchor, font=f_obj,
                            fill=fg_col, tags="frozen_row"
                        )
                self.create_line(
                    vx0, frozen_y1, vx1, frozen_y1,
                    fill=self._accent_color, width=2, tags="frozen_row"
                )
            else:
                r0_y1 = self.row_to_y(0) + self.get_row_height(0)
                self.create_line(
                    vx0, r0_y1, vx1, r0_y1,
                    fill=self._accent_color, width=2, tags="frozen_row"
                )

        # Floating Header Row (Columns A, B, C...)
        hdr_y0 = vy0
        hdr_y1 = vy0 + self.header_row_height

        self.create_rectangle(
            vx0, hdr_y0, vx1, hdr_y1,
            fill=self._header_bg, outline=self._grid_line_color, width=1, tags="header_row"
        )

        for c in range(start_col, end_col + 1):
            x = self.col_to_x(c)
            w = self.get_col_width(c)
            self.create_rectangle(
                x, hdr_y0, x + w, hdr_y1,
                fill=self._header_bg, outline=self._grid_line_color, width=1, tags="header_row"
            )
            self.create_text(
                x + w // 2, hdr_y0 + self.header_row_height // 2,
                text=col_index_to_letter(c), font=("Segoe UI", f_size, "normal"),
                fill=self._header_fg, tags="header_row"
            )

        # Floating Header Column (Rows 1, 2, 3...)
        hdr_x0 = vx0
        hdr_x1 = vx0 + self.header_col_width

        self.create_rectangle(
            hdr_x0, vy0, hdr_x1, vy1,
            fill=self._header_bg, outline=self._grid_line_color, width=1, tags="header_col"
        )

        for r in range(start_row, end_row + 1):
            y = self.row_to_y(r)
            h = self.get_row_height(r)
            is_frozen_row0 = (r == 0 and self.freeze_top_row)
            bg_row = "#ede9fe" if is_frozen_row0 else self._header_bg
            fg_row = self._accent_color if is_frozen_row0 else self._header_fg

            self.create_rectangle(
                hdr_x0, y, hdr_x1, y + h,
                fill=bg_row, outline=self._grid_line_color, width=1, tags="header_col"
            )
            self.create_text(
                hdr_x0 + self.header_col_width // 2, y + h // 2,
                text=str(r + 1), font=("Segoe UI", f_size, "bold" if is_frozen_row0 else "normal"),
                fill=fg_row, tags="header_col"
            )

        # Pinned Row 1 Header in Left Gutter when scrolled down
        if self.freeze_top_row and vy0 > 0:
            frozen_y0 = vy0 + self.header_row_height
            frozen_h = self.get_row_height(0)
            frozen_y1 = frozen_y0 + frozen_h
            self.create_rectangle(
                hdr_x0, frozen_y0, hdr_x1, frozen_y1,
                fill="#ede9fe", outline=self._grid_line_color, width=1, tags="frozen_hdr"
            )
            self.create_text(
                hdr_x0 + self.header_col_width // 2, frozen_y0 + frozen_h // 2,
                text="1", font=("Segoe UI", f_size, "bold"),
                fill=self._accent_color, tags="frozen_hdr"
            )

        # Top-Left Corner Box
        self.create_rectangle(
            vx0, vy0, vx0 + self.header_col_width, vy0 + self.header_row_height,
            fill="#e9e5f5", outline=self._grid_line_color, width=1, tags="corner"
        )
        self.create_polygon(
            vx0 + self.header_col_width - 12, vy0 + self.header_row_height - 4,
            vx0 + self.header_col_width - 4, vy0 + self.header_row_height - 12,
            vx0 + self.header_col_width - 4, vy0 + self.header_row_height - 4,
            fill="#a78bfa", outline="", tags="corner"
        )

        # Ensure active selection outlines remain below newly created headers/corner,
        # while frozen Row 0 selection outlines stay above frozen_row and below headers/corner.
        for hdr_tag in ("frozen_row", "frozen_hdr", "header_row", "header_col", "corner"):
            if self.find_withtag(hdr_tag) and self.find_withtag("sel_fg"):
                self.tag_lower("sel_fg", hdr_tag)
                break
        if self.find_withtag("frozen_sel_fg"):
            if self.find_withtag("frozen_row"):
                self.tag_raise("frozen_sel_fg", "frozen_row")
            for hdr_tag in ("frozen_hdr", "header_row", "header_col", "corner"):
                if self.find_withtag(hdr_tag):
                    self.tag_lower("frozen_sel_fg", hdr_tag)
                    break

        self._draw_header_highlights(start_col, end_col, start_row, end_row)
        if self.find_withtag("editor_win"):
            self.tag_raise("editor_win")

    def _draw_selection_layers(self, start_col: int, end_col: int, start_row: int, end_row: int):
        """Draw selection tint (background) and hollow selection borders (foreground)."""
        self.delete("sel_overlay")
        vx0 = self.canvasx(0)
        vy0 = self.canvasy(0)

        min_sr = min(self.sel_start[0], self.sel_end[0])
        max_sr = max(self.sel_start[0], self.sel_end[0])
        min_sc = min(self.sel_start[1], self.sel_end[1])
        max_sc = max(self.sel_start[1], self.sel_end[1])

        sel_x1 = self.col_to_x(min_sc)
        sel_y1 = self.row_to_y(min_sr)
        sel_x2 = self.col_to_x(max_sc) + self.get_col_width(max_sc)
        sel_y2 = self.row_to_y(max_sr) + self.get_row_height(max_sr)

        # 1. Background selection tint layer ("sel_bg") - only for multi-cell selections
        if max_sr > min_sr or max_sc > min_sc:
            self.create_rectangle(
                sel_x1, sel_y1, sel_x2, sel_y2,
                fill=self._selection_bg, outline="",
                tags=("sel_overlay", "sel_bg")
            )
            vis_r0, vis_r1 = max(start_row, min_sr), min(end_row, max_sr)
            vis_c0, vis_c1 = max(start_col, min_sc), min(end_col, max_sc)
            ac_r, ac_c = self.active_cell
            for r in range(vis_r0, vis_r1 + 1):
                for c in range(vis_c0, vis_c1 + 1):
                    if (r, c) == (ac_r, ac_c):
                        continue
                    bg_hex = _normalize_hex_color(self.engine.cell_styles.get((r, c), {}).get("bg"))
                    if bg_hex:
                        cx1 = self.col_to_x(c)
                        cy1 = self.row_to_y(r)
                        self.create_rectangle(
                            cx1, cy1, cx1 + self.get_col_width(c), cy1 + self.get_row_height(r),
                            fill=_blend_hex_colors(bg_hex, self._selection_bg, 0.72), outline="",
                            tags=("sel_overlay", "sel_bg")
                        )
            # Active anchor cell preserves its crisp fill inside multi-cell selection (Excel convention)
            ac_x = self.col_to_x(ac_c)
            ac_y = self.row_to_y(ac_r)
            ac_w = self.get_col_width(ac_c)
            ac_h = self.get_row_height(ac_r)
            st = self.engine.cell_styles.get((ac_r, ac_c), {})
            anchor_bg = _normalize_hex_color(st.get("bg")) or "#ffffff"
            self.create_rectangle(
                ac_x, ac_y, ac_x + ac_w, ac_y + ac_h,
                fill=anchor_bg, outline="",
                tags=("sel_overlay", "sel_bg")
            )
            # Lower sel_bg below grid and cell_text, while keeping cell_bg beneath sel_bg
            if self.find_withtag("grid"):
                self.tag_lower("sel_bg", "grid")
            elif self.find_withtag("cell_text"):
                self.tag_lower("sel_bg", "cell_text")
            else:
                self.tag_lower("sel_bg")
            if self.find_withtag("cell_bg"):
                self.tag_lower("cell_bg", "sel_bg")

        # 2. Foreground outline layer ("sel_fg") - hollow borders and fill handle
        if max_sr > min_sr or max_sc > min_sc:
            self.create_rectangle(
                sel_x1, sel_y1, sel_x2, sel_y2,
                fill="", outline=self._selection_border, width=1.5,
                tags=("sel_overlay", "sel_fg")
            )

        # Drag-fill preview rectangle
        if self.is_dragging_fill and self.fill_start_range and self.fill_current_cell:
            (sr1, sc1), (sr2, sc2) = self.fill_start_range
            fr, fc = self.fill_current_cell
            px1 = self.col_to_x(min(sc1, fc))
            py1 = self.row_to_y(min(sr1, fr))
            px2 = self.col_to_x(max(sc2, fc)) + self.get_col_width(max(sc2, fc))
            py2 = self.row_to_y(max(sr2, fr)) + self.get_row_height(max(sr2, fr))
            self.create_rectangle(
                px1, py1, px2, py2,
                fill="", outline=self._accent_color, width=1.5, dash=(4, 3),
                tags=("sel_overlay", "sel_fg")
            )

        # Active single cell border
        ac_r, ac_c = self.active_cell
        ac_x = self.col_to_x(ac_c)
        ac_y = self.row_to_y(ac_r)
        ac_w = self.get_col_width(ac_c)
        ac_h = self.get_row_height(ac_r)
        self.create_rectangle(
            ac_x, ac_y, ac_x + ac_w, ac_y + ac_h,
            fill="", outline=self._accent_color, width=2,
            tags=("sel_overlay", "sel_fg")
        )

        # If Row 0 is active cell or multi-cell selection is pinned in frozen row while scrolled down:
        if self.freeze_top_row and vy0 > 0:
            frozen_y0 = vy0 + self.header_row_height
            frozen_y1 = frozen_y0 + self.get_row_height(0)
            if (max_sr > min_sr or max_sc > min_sc) and min_sr == 0 and max_sr == 0:
                self.create_rectangle(
                    sel_x1, frozen_y0, sel_x2, frozen_y1,
                    fill="", outline=self._selection_border, width=1.5,
                    tags=("sel_overlay", "frozen_sel_fg")
                )
            if ac_r == 0:
                self.create_rectangle(
                    ac_x, frozen_y0, ac_x + ac_w, frozen_y1,
                    fill="", outline=self._accent_color, width=2,
                    tags=("sel_overlay", "frozen_sel_fg")
                )

        # Fill handle square (using frozen-aware bounding box)
        _fh_x0, _fh_y0, fh_x, fh_y = self._get_selection_bbox_canvas()
        fh_tag = "frozen_sel_fg" if (self.freeze_top_row and vy0 > 0 and max_sr == 0) else "sel_fg"
        self.create_rectangle(
            fh_x - 4, fh_y - 4, fh_x + 2, fh_y + 2,
            fill=self._accent_color, outline="#ffffff", width=1,
            tags=("sel_overlay", fh_tag)
        )

        # Lower sel_fg below floating headers and corner box; keep frozen_sel_fg above frozen_row
        for hdr_tag in ("frozen_row", "frozen_hdr", "header_row", "header_col", "corner"):
            if self.find_withtag(hdr_tag):
                self.tag_lower("sel_fg", hdr_tag)
                break
        if self.find_withtag("frozen_sel_fg"):
            if self.find_withtag("frozen_row"):
                self.tag_raise("frozen_sel_fg", "frozen_row")
            for hdr_tag in ("frozen_hdr", "header_row", "header_col", "corner"):
                if self.find_withtag(hdr_tag):
                    self.tag_lower("frozen_sel_fg", hdr_tag)
                    break

    def _draw_header_highlights(self, start_col: int, end_col: int, start_row: int, end_row: int):
        """Draw active column and row header highlights tagged 'hdr_overlay'."""
        self.delete("hdr_overlay")
        vx0 = self.canvasx(0)
        vy0 = self.canvasy(0)
        f_size = max(7, min(24, int(9 * self.zoom_factor)))

        min_sr = min(self.sel_start[0], self.sel_end[0])
        max_sr = max(self.sel_start[0], self.sel_end[0])
        min_sc = min(self.sel_start[1], self.sel_end[1])
        max_sc = max(self.sel_start[1], self.sel_end[1])

        # Active Column Header Highlights
        hdr_y0 = vy0
        hdr_y1 = vy0 + self.header_row_height
        vis_min_c = max(min_sc, start_col)
        vis_max_c = min(max_sc, end_col)
        for c in range(vis_min_c, vis_max_c + 1):
            if c < self.total_cols:
                x = self.col_to_x(c)
                w = self.get_col_width(c)
                if x + w > vx0 + self.header_col_width:
                    bx1 = max(x, vx0 + self.header_col_width)
                    self.create_rectangle(
                        bx1, hdr_y0, x + w, hdr_y1,
                        fill=self._header_active_bg, outline=self._grid_line_color, width=1,
                        tags="hdr_overlay"
                    )
                    self.create_text(
                        x + w // 2, hdr_y0 + self.header_row_height // 2,
                        text=col_index_to_letter(c), font=("Segoe UI", f_size, "bold"),
                        fill=self._header_active_fg, tags="hdr_overlay"
                    )

        # Active Row Header Highlights
        hdr_x0 = vx0
        hdr_x1 = vx0 + self.header_col_width
        vis_min_r = max(min_sr, start_row)
        vis_max_r = min(max_sr, end_row)
        for r in range(vis_min_r, vis_max_r + 1):
            if r < self.total_rows:
                y = self.row_to_y(r)
                h = self.get_row_height(r)
                if y + h > vy0 + self.header_row_height:
                    by1 = max(y, vy0 + self.header_row_height)
                    self.create_rectangle(
                        hdr_x0, by1, hdr_x1, y + h,
                        fill=self._header_active_bg, outline=self._grid_line_color, width=1,
                        tags="hdr_overlay"
                    )
                    self.create_text(
                        hdr_x0 + self.header_col_width // 2, y + h // 2,
                        text=str(r + 1), font=("Segoe UI", f_size, "bold"),
                        fill=self._header_active_fg, tags="hdr_overlay"
                    )

        # If Row 0 is selected and freeze_top_row is active while scrolled down:
        if self.freeze_top_row and vy0 > 0 and min_sr <= 0 <= max_sr:
            frozen_y0 = vy0 + self.header_row_height
            frozen_y1 = frozen_y0 + self.get_row_height(0)
            self.create_rectangle(
                hdr_x0, frozen_y0, hdr_x1, frozen_y1,
                fill=self._header_active_bg, outline=self._grid_line_color, width=1,
                tags="hdr_overlay"
            )
            self.create_text(
                hdr_x0 + self.header_col_width // 2, frozen_y0 + self.get_row_height(0) // 2,
                text="1", font=("Segoe UI", f_size, "bold"),
                fill=self._header_active_fg, tags="hdr_overlay"
            )

        # Lower hdr_overlay below corner box
        if self.find_withtag("corner"):
            self.tag_lower("hdr_overlay", "corner")

    def _redraw_selection_only(self):
        """Sub-millisecond fast-path: updates selection layers and header highlights."""
        vx0 = self.canvasx(0)
        vy0 = self.canvasy(0)
        vw = max(600, self.winfo_width())
        vh = max(400, self.winfo_height())
        vx1 = vx0 + vw
        vy1 = vy0 + vh

        start_col = max(0, self.x_to_col(int(vx0)) - 2)
        end_col = min(self.total_cols - 1, self.x_to_col(int(vx1)) + 2)
        start_row = max(0, self.y_to_row(int(vy0)) - 2)
        end_row = min(self.total_rows - 1, self.y_to_row(int(vy1)) + 2)

        self._draw_selection_layers(start_col, end_col, start_row, end_row)
        self._draw_header_highlights(start_col, end_col, start_row, end_row)

    def _fast_or_full_redraw(self):
        """Redraw selection layer quickly if viewport offset has not changed."""
        vx0 = self.canvasx(0)
        vy0 = self.canvasy(0)
        if self._last_vx0 == vx0 and self._last_vy0 == vy0:
            self._redraw_selection_only()
        else:
            self.redraw()

    def _format_display_value(self, val: Any, row: int, col: int) -> str:
        """Format number according to cell styling."""
        if val is None:
            return ""
        fmt = self.engine.cell_styles.get((row, col), {}).get("format", "general")
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            if fmt == "fixed2":
                return f"{val:,.2f}"
            if fmt == "currency":
                return f"${val:,.2f}"
            if fmt == "percent":
                return f"{val * 100:.1f}%"
            if isinstance(val, float):
                if val.is_integer():
                    return str(int(val))
                return f"{val:.4f}".rstrip("0").rstrip(".")
            return str(val)
        return str(val)

    # -------------------------------------------------------------------------
    # Event Handlers, Mouse Interaction & Hover Inspector
    # -------------------------------------------------------------------------

    def _setup_bindings(self):
        """Bind keyboard, mouse, mousewheel, navigation, and resize events."""
        self.bind("<Button-1>", self._on_button_1)
        self.bind("<B1-Motion>", self._on_b1_motion)
        self.bind("<ButtonRelease-1>", self._on_b1_release)
        self.bind("<Double-Button-1>", self._on_double_click)
        self.bind("<Motion>", self._on_mouse_motion)
        self.bind("<Leave>", self._on_mouse_leave)
        self.bind("<Configure>", lambda e: self.redraw())

        # Mousewheel Scrolling & Zooming
        self.bind("<MouseWheel>", self._on_mousewheel)
        self.bind("<Shift-MouseWheel>", self._on_shift_mousewheel)
        self.bind("<Control-MouseWheel>", self._on_ctrl_mousewheel)

        # Standard Arrow Keys (Single step & Shift range extension)
        self.bind("<Up>", lambda e: self._move_active(-1, 0, bool(e.state & 0x0001)))
        self.bind("<Down>", lambda e: self._move_active(1, 0, bool(e.state & 0x0001)))
        self.bind("<Left>", lambda e: self._move_active(0, -1, bool(e.state & 0x0001)))
        self.bind("<Right>", lambda e: self._move_active(0, 1, bool(e.state & 0x0001)))

        self.bind("<Shift-Up>", lambda e: self._move_active(-1, 0, True))
        self.bind("<Shift-Down>", lambda e: self._move_active(1, 0, True))
        self.bind("<Shift-Left>", lambda e: self._move_active(0, -1, True))
        self.bind("<Shift-Right>", lambda e: self._move_active(0, 1, True))

        # Ctrl + Arrow section jumps
        self.bind("<Control-Up>", lambda e: self._move_jump(-1, 0, False))
        self.bind("<Control-Down>", lambda e: self._move_jump(1, 0, False))
        self.bind("<Control-Left>", lambda e: self._move_jump(0, -1, False))
        self.bind("<Control-Right>", lambda e: self._move_jump(0, 1, False))

        # Ctrl + Shift + Arrow section jump selection
        self.bind("<Control-Shift-Up>", lambda e: self._move_jump(-1, 0, True))
        self.bind("<Control-Shift-Down>", lambda e: self._move_jump(1, 0, True))
        self.bind("<Control-Shift-Left>", lambda e: self._move_jump(0, -1, True))
        self.bind("<Control-Shift-Right>", lambda e: self._move_jump(0, 1, True))

        # Tab and Enter
        self.bind("<Tab>", self._on_tab_key)
        self.bind("<ISO_Left_Tab>", self._on_shift_tab_key)
        self.bind("<Shift-Tab>", self._on_shift_tab_key)
        self.bind("<Return>", self._on_return_key)
        self.bind("<Shift-Return>", self._on_shift_return_key)

        # Selection shortcuts
        self.bind("<Shift-space>", self._on_select_row_shortcut)
        self.bind("<Control-space>", self._on_select_col_shortcut)

        # Toggle word wrap on selection
        self.bind("<Control-Shift-W>", lambda e: (self.tab_owner.toggle_wrap_selection() if hasattr(self.tab_owner, "toggle_wrap_selection") else None, "break")[1])
        self.bind("<Control-Shift-w>", lambda e: (self.tab_owner.toggle_wrap_selection() if hasattr(self.tab_owner, "toggle_wrap_selection") else None, "break")[1])

        # Rapid fill, date insertion & formatting shortcuts
        self.bind("<Control-d>", lambda e: (self.fill_down_selection(), "break")[1])
        self.bind("<Control-D>", lambda e: (self.fill_down_selection(), "break")[1])
        self.bind("<Control-r>", lambda e: (self.fill_right_selection(), "break")[1])
        self.bind("<Control-R>", lambda e: (self.fill_right_selection(), "break")[1])
        self.bind("<Control-semicolon>", lambda e: (self.insert_today_date(), "break")[1])
        self.bind("<Control-b>", lambda e: (self.toggle_bold_selection(), "break")[1])
        self.bind("<Control-B>", lambda e: (self.toggle_bold_selection(), "break")[1])
        self.bind("<Control-i>", lambda e: (self.toggle_italic_selection(), "break")[1])
        self.bind("<Control-I>", lambda e: (self.toggle_italic_selection(), "break")[1])
        self.bind("<Control-u>", lambda e: (self.toggle_underline_selection(), "break")[1])
        self.bind("<Control-U>", lambda e: (self.toggle_underline_selection(), "break")[1])

        # Direct Clipboard, Undo/Redo & Select-All bindings (only when not inline editing)
        def _grid_chord(action):
            def _h(e=None):
                if self.is_editing:
                    return None
                action()
                return "break"
            return _h

        self.bind("<Control-c>", _grid_chord(self.copy_selection))
        self.bind("<Control-C>", _grid_chord(self.copy_selection))
        self.bind("<Control-x>", _grid_chord(self.cut_selection))
        self.bind("<Control-X>", _grid_chord(self.cut_selection))
        self.bind("<Control-v>", _grid_chord(self.paste_clipboard))
        self.bind("<Control-V>", _grid_chord(self.paste_clipboard))
        self.bind("<Control-z>", _grid_chord(self.undo))
        self.bind("<Control-Z>", _grid_chord(self.undo))
        self.bind("<Control-y>", _grid_chord(self.redo))
        self.bind("<Control-a>", _grid_chord(self.select_all_cells))

        # Home / End / Page Navigation
        self.bind("<Home>", self._on_home_key)
        self.bind("<Control-Home>", self._on_ctrl_home_key)
        self.bind("<Control-End>", self._on_ctrl_end_key)
        self.bind("<Prior>", self._on_page_up)
        self.bind("<Next>", self._on_page_down)

        self.bind("<Delete>", lambda e: self.clear_selected_cells())
        self.bind("<BackSpace>", lambda e: self.clear_selected_cells())
        self.bind("<F2>", lambda e: self.start_inline_edit())
        self.bind("<Unmap>", self._on_grid_unmap_or_destroy)
        self.bind("<Destroy>", self._on_grid_unmap_or_destroy)

        # Typing alphanumeric starts editing immediately
        self.bind("<Key>", self._on_key_press)

    def _on_grid_unmap_or_destroy(self, event=None):
        """Clean up floating popups and active timers when tab switches or grid is destroyed."""
        if event is not None and getattr(event, "widget", self) is not self:
            return
        self._cancel_hover_tooltip()
        self._hide_formula_autocomplete()
        self._cancel_edge_auto_scroll()

    def _on_mousewheel(self, event):
        if not event.delta:
            return "break"
        steps = int(-1 * (event.delta / 120) * 3) if abs(event.delta) >= 120 else (-1 if event.delta > 0 else 1)
        self.yview_scroll(steps, "units")
        return "break"

    def _on_shift_mousewheel(self, event):
        if not event.delta:
            return "break"
        steps = int(-1 * (event.delta / 120) * 3) if abs(event.delta) >= 120 else (-1 if event.delta > 0 else 1)
        self.xview_scroll(steps, "units")
        return "break"

    def _on_ctrl_mousewheel(self, event):
        if event.delta and event.delta > 0:
            self.set_zoom(self.zoom_factor + 0.1)
        elif event.delta and event.delta < 0:
            self.set_zoom(self.zoom_factor - 0.1)
        return "break"

    def set_zoom(self, zoom_factor: float):
        """Set spreadsheet zoom scale (0.5 to 2.5) and refresh layout."""
        self.zoom_factor = max(0.5, min(2.5, float(zoom_factor)))
        self.config(
            xscrollincrement=max(10, int(20 * self.zoom_factor)),
            yscrollincrement=max(12, int(24 * self.zoom_factor)),
        )
        self.recompute_bounds()
        self.redraw()

    def _get_selection_bbox_canvas(self) -> Tuple[int, int, int, int]:
        """Return (x0, y0, x1, y1) canvas bounding box of active selection."""
        (min_r, min_c), (max_r, max_c) = self.get_selected_range()
        x0 = self.col_to_x(min_c)
        x1 = self.col_to_x(max_c) + self.get_col_width(max_c)
        vy0 = self.canvasy(0)
        if self.freeze_top_row and vy0 > 0 and min_r == 0:
            y0 = int(vy0 + self.header_row_height)
        else:
            y0 = self.row_to_y(min_r)
        if self.freeze_top_row and vy0 > 0 and max_r == 0:
            y1 = int(vy0 + self.header_row_height + self.get_row_height(0))
        else:
            y1 = self.row_to_y(max_r) + self.get_row_height(max_r)
        return x0, y0, x1, y1

    def _is_on_fill_handle(self, cx: float, cy: float) -> bool:
        """Return True if canvas coordinate is on the selection fill handle square."""
        if cy <= self.canvasy(0) + self.header_row_height or cx <= self.canvasx(0) + self.header_col_width:
            return False
        _x0, _y0, x1, y1 = self._get_selection_bbox_canvas()
        return abs(cx - x1) <= 7 and abs(cy - y1) <= 7

    def _is_on_selection_bottom_edge(self, cx: float, cy: float) -> bool:
        """Return True if canvas coordinate is along the bottom border edge of active selection."""
        if cy <= self.canvasy(0) + self.header_row_height or cx <= self.canvasx(0) + self.header_col_width:
            return False
        x0, _y0, x1, y1 = self._get_selection_bbox_canvas()
        return (x0 + 4) <= cx <= (x1 + 7) and abs(cy - y1) <= 4

    def _on_mouse_motion(self, event):
        """Update cursor for col/row resize divider, fill-handle hover, or cell hover inspector."""
        if self.resizing_col is not None or self.resizing_row is not None or self.is_dragging_fill:
            return
        cx = self.canvasx(event.x)
        cy = self.canvasy(event.y)
        vx0 = self.canvasx(0)
        vy0 = self.canvasy(0)
        in_corner = (cx <= vx0 + self.header_col_width and cy <= vy0 + self.header_row_height)

        # 1. Fill-handle or bottom fill edge hover
        if not in_corner and (self._is_on_fill_handle(cx, cy) or self._is_on_selection_bottom_edge(cx, cy)):
            self.config(cursor="crosshair")
            self._cancel_hover_tooltip()
            return

        # 2. Column divider hover
        if not in_corner and cy <= vy0 + self.header_row_height and cx > vx0 + self.header_col_width:
            col = self._get_divider_col_at_x(cx)
            if col is not None:
                self.config(cursor="sb_h_double_arrow")
                self._cancel_hover_tooltip()
                return

        # 3. Row divider hover
        if not in_corner and cx <= vx0 + self.header_col_width and cy > vy0 + self.header_row_height:
            row = self._get_divider_row_at_y(cy)
            if row is not None:
                self.config(cursor="sb_v_double_arrow")
                self._cancel_hover_tooltip()
                return

        self.config(cursor="")

        # 4. Schedule cell hover inspector tooltip
        if in_corner or cx < vx0 + self.header_col_width or cy < vy0 + self.header_row_height:
            self._cancel_hover_tooltip()
            return
        r = self.canvas_y_to_row(cy)
        c = self.x_to_col(int(cx))
        if r >= 0 and c >= 0 and not self.is_editing:
            self._schedule_hover_tooltip(r, c, event.x_root, event.y_root)
        else:
            self._cancel_hover_tooltip()

    def _get_divider_col_at_x(self, cx: float) -> Optional[int]:
        """Detect if cursor is within 4 pixels of a column divider."""
        cur_x = self.header_col_width
        for c in range(self.total_cols):
            cur_x += self.get_col_width(c)
            if abs(cx - cur_x) <= 4:
                return c
        return None

    def _get_divider_row_at_y(self, cy: float) -> Optional[int]:
        """Detect if cursor is within 4 pixels of a row divider."""
        vy0 = self.canvasy(0)
        if self.freeze_top_row and vy0 > 0:
            frozen_y1 = vy0 + self.header_row_height + self.get_row_height(0)
            if abs(cy - frozen_y1) <= 4:
                return 0
        cur_y = self.header_row_height
        for r in range(self.total_rows):
            cur_y += self.get_row_height(r)
            if abs(cy - cur_y) <= 4:
                return r
        return None

    # -------------------------------------------------------------------------
    # Cell Hover Inspector Callout
    # -------------------------------------------------------------------------

    def _schedule_hover_tooltip(self, r: int, c: int, root_x: int, root_y: int):
        if self._hover_cell == (r, c):
            return
        self._cancel_hover_tooltip()
        self._hover_cell = (r, c)
        self._hover_after_id = self.after(450, lambda: self._show_hover_tooltip(r, c, root_x, root_y))

    def _cancel_hover_tooltip(self):
        if self._hover_after_id:
            try:
                self.after_cancel(self._hover_after_id)
            except Exception:
                pass
            self._hover_after_id = None
        self._hover_cell = None
        if self._hover_tip_window:
            try:
                self._hover_tip_window.destroy()
            except Exception:
                pass
            self._hover_tip_window = None

    def _on_mouse_leave(self, event=None):
        self._cancel_hover_tooltip()

    def _show_hover_tooltip(self, r: int, c: int, root_x: int, root_y: int):
        if self._hover_tip_window or not self.winfo_exists():
            return
        raw = self.engine.get_raw(r, c)
        val = self.engine.get_value(r, c)
        if raw == "" and val == "":
            return

        ref_str = cell_to_ref(r, c)
        tip_lines = []
        is_formula = str(raw).startswith("=")
        if is_formula:
            tip_lines.append(f"Cell {ref_str}")
            tip_lines.append(f"Formula: {raw}")
            tip_lines.append(f"Value: {self._format_display_value(val, r, c)}")
        else:
            txt = str(val) if val is not None else ""
            font_obj = self._get_font("Segoe UI", max(7, min(24, int(9 * self.zoom_factor))), "normal")
            w = self.get_col_width(c)
            if font_obj.measure(txt) > w - 12 or len(txt) > 30 or "\n" in txt:
                tip_lines.append(f"Cell {ref_str}:")
                tip_lines.append(txt)
            else:
                return

        tip_text = "\n".join(tip_lines)
        self._hover_tip_window = tw = tk.Toplevel(self)
        tw.wm_overrideredirect(True)
        lbl = tk.Label(
            tw, text=tip_text, justify=tk.LEFT,
            background="#2e1065", foreground="#faf5ff",
            relief=tk.SOLID, borderwidth=1,
            font=("Segoe UI", 9), padx=8, pady=5,
            wraplength=340
        )
        lbl.pack()
        tw.update_idletasks()
        tw.wm_geometry(f"+{root_x + 12}+{root_y + 14}")

    def _is_expecting_formula_ref(self) -> bool:
        """Check if active inline editor or formula bar expects a cell reference insertion."""
        if self.is_dragging_ref:
            return True
        if not self.is_editing or not self.editor_entry:
            return False
        if isinstance(self.editor_entry, tk.Text):
            txt = self.editor_entry.get("1.0", "end-1c")
            prefix = self.editor_entry.get("1.0", tk.INSERT).rstrip()
        else:
            txt = self.editor_entry.get()
            pos = self.editor_entry.index(tk.INSERT)
            prefix = txt[:pos].rstrip()
        if not txt.startswith("="):
            return False
        if not prefix:
            return False
        return prefix[-1] in ('=', '(', '+', '-', '*', '/', ',', '^', '<', '>', '&', ':')

    def _on_button_1(self, event):
        self.focus_set()
        self._cancel_hover_tooltip()
        cx = self.canvasx(event.x)
        cy = self.canvasy(event.y)
        vx0 = self.canvasx(0)
        vy0 = self.canvasy(0)
        in_corner = (cx <= vx0 + self.header_col_width and cy <= vy0 + self.header_row_height)

        # 1. Fill handle / bottom fill edge click
        (min_r, min_c), (max_r, max_c) = self.get_selected_range()
        if not in_corner and (self._is_on_fill_handle(cx, cy) or self._is_on_selection_bottom_edge(cx, cy)):
            if self.is_editing:
                self.commit_inline_edit()
            self.is_dragging_fill = True
            self._fill_drag_moved = False
            self.fill_start_range = ((min_r, min_c), (max_r, max_c))
            self.fill_current_cell = (max_r, max_c)
            return

        # 2. Column divider drag
        divider_col = None if in_corner else self._get_divider_col_at_x(cx)
        if not in_corner and cy <= vy0 + self.header_row_height and cx > vx0 + self.header_col_width and divider_col is not None:
            self.resizing_col = divider_col
            self.resize_start_x = event.x
            self.resize_start_w = self.get_col_width(divider_col)
            return

        # 3. Row divider drag
        divider_row = None if in_corner else self._get_divider_row_at_y(cy)
        if not in_corner and cx <= vx0 + self.header_col_width and cy > vy0 + self.header_row_height and divider_row is not None:
            self.resizing_row = divider_row
            self.resize_start_y = event.y
            self.resize_start_h = self.get_row_height(divider_row)
            return

        # 4. Point-and-click formula reference insertion
        row = self.canvas_y_to_row(cy)
        col = self.x_to_col(int(cx))
        if not in_corner and cx >= vx0 + self.header_col_width and cy >= vy0 + self.header_row_height and self._is_expecting_formula_ref() and row >= 0 and col >= 0:
            self.is_dragging_ref = True
            self.ref_start_cell = (row, col)
            if isinstance(self.editor_entry, tk.Text):
                self._ref_token_start_idx = self.editor_entry.index(tk.INSERT)
                ref_str = cell_to_ref(row, col)
                self.editor_entry.insert(tk.INSERT, ref_str)
            else:
                pos = self.editor_entry.index(tk.INSERT)
                self._ref_token_start_idx = pos
                ref_str = cell_to_ref(row, col)
                self.editor_entry.insert(pos, ref_str)
                self.editor_entry.icursor(pos + len(ref_str))
            self._on_editor_change()
            return

        # Commit existing inline edit if open
        if self.is_editing:
            self.commit_inline_edit()
        self.delete("formula_ref_hl")

        # Click on Top-Left Corner -> Select All
        if cx < vx0 + self.header_col_width and cy < vy0 + self.header_row_height:
            self.select_all_cells()
            return

        # Click on Column Header -> Select Columns (with Shift drag/click support)
        if cy < vy0 + self.header_row_height:
            col = self.x_to_col(int(cx))
            if col >= 0:
                self.select_mode = "col"
                self.is_selecting = True
                if event.state & 0x0001:  # Shift held
                    self.sel_end = (self.total_rows - 1, col)
                else:
                    self.active_cell = (0, col)
                    self.sel_start = (0, col)
                    self.sel_end = (self.total_rows - 1, col)
                self._notify_select()
                self._fast_or_full_redraw()
            return

        # Click on Row Header -> Select Rows (with Shift drag/click support)
        if cx < vx0 + self.header_col_width:
            row = self.canvas_y_to_row(cy)
            if row >= 0:
                self.select_mode = "row"
                self.is_selecting = True
                if event.state & 0x0001:  # Shift held
                    self.sel_end = (row, self.total_cols - 1)
                else:
                    self.active_cell = (row, 0)
                    self.sel_start = (row, 0)
                    self.sel_end = (row, self.total_cols - 1)
                self._notify_select()
                self._fast_or_full_redraw()
            return

        # Normal Cell Click
        if row >= 0 and col >= 0:
            self.select_mode = "cell"
            if event.state & 0x0001:  # Shift-click
                self.sel_end = (row, col)
            else:
                self.active_cell = (row, col)
                self.sel_start = (row, col)
                self.sel_end = (row, col)
            self.is_selecting = True
            self._notify_select()
            self._fast_or_full_redraw()

    def _on_b1_motion(self, event):
        if self.resizing_col is not None:
            dx = event.x - self.resize_start_x
            new_w = max(35, self.resize_start_w + dx)
            self.col_widths[self.resizing_col] = max(30, int(new_w / self.zoom_factor))
            self.recompute_bounds()
            self.redraw()
            return

        if self.resizing_row is not None:
            dy = event.y - self.resize_start_y
            new_h = max(16, self.resize_start_h + dy)
            self.row_heights[self.resizing_row] = max(16, int(new_h / self.zoom_factor))
            self.recompute_bounds()
            self.redraw()
            return

        cx = self.canvasx(event.x)
        cy = self.canvasy(event.y)
        row = self.canvas_y_to_row(cy)
        col = self.x_to_col(int(cx))

        if self.is_dragging_fill:
            self._check_edge_auto_scroll(event.x, event.y)
            if row >= 0 and col >= 0:
                if (row, col) != self.fill_current_cell:
                    self._fill_drag_moved = True
                self.fill_current_cell = (row, col)
                self._fast_or_full_redraw()
            return

        if self.is_dragging_ref and self.ref_start_cell and self.editor_entry:
            self._check_edge_auto_scroll(event.x, event.y)
            if row >= 0 and col >= 0:
                r1, c1 = self.ref_start_cell
                min_r, max_r = min(r1, row), max(r1, row)
                min_c, max_c = min(c1, col), max(c1, col)
                if min_r == max_r and min_c == max_c:
                    token = cell_to_ref(min_r, min_c)
                else:
                    token = f"{cell_to_ref(min_r, min_c)}:{cell_to_ref(max_r, max_c)}"

                if isinstance(self.editor_entry, tk.Text):
                    start_idx = self._ref_token_start_idx or "1.0"
                    self.editor_entry.delete(start_idx, tk.INSERT)
                    self.editor_entry.insert(tk.INSERT, token)
                else:
                    cur_txt = self.editor_entry.get()
                    start_idx = self._ref_token_start_idx if self._ref_token_start_idx is not None else 0
                    end_idx = start_idx
                    while end_idx < len(cur_txt) and (cur_txt[end_idx].isalnum() or cur_txt[end_idx] in ('$', ':')):
                        end_idx += 1
                    new_txt = cur_txt[:start_idx] + token + cur_txt[end_idx:]
                    self.editor_entry.delete(0, tk.END)
                    self.editor_entry.insert(0, new_txt)
                    self.editor_entry.icursor(start_idx + len(token))
                self._on_editor_change()
            return

        if self.is_selecting:
            self._check_edge_auto_scroll(event.x, event.y)
            if self.select_mode == "col" and col >= 0:
                self.sel_end = (self.total_rows - 1, col)
                self._notify_select()
                self._fast_or_full_redraw()
            elif self.select_mode == "row" and row >= 0:
                self.sel_end = (row, self.total_cols - 1)
                self._notify_select()
                self._fast_or_full_redraw()
            elif row >= 0 and col >= 0:
                self.sel_end = (row, col)
                self._notify_select()
                self._fast_or_full_redraw()

    def _check_edge_auto_scroll(self, ex: int, ey: int):
        """Start or maintain repeating edge scroll timer while pointer drags near viewport borders."""
        self._last_drag_xy = (ex, ey)
        vw = max(100, self.winfo_width())
        vh = max(100, self.winfo_height())
        near_edge = (
            ex < self.header_col_width + 18
            or ex > vw - 24
            or ey < self.header_row_height + 18
            or ey > vh - 24
        )
        if near_edge:
            if self._auto_scroll_after_id is None:
                self._auto_scroll_after_id = self.after(45, self._perform_edge_auto_scroll)
        else:
            self._cancel_edge_auto_scroll()

    def _cancel_edge_auto_scroll(self):
        if self._auto_scroll_after_id is not None:
            try:
                self.after_cancel(self._auto_scroll_after_id)
            except Exception:
                pass
            self._auto_scroll_after_id = None

    def _perform_edge_auto_scroll(self):
        """Advance viewport smoothly when drag-selecting past canvas edges."""
        self._auto_scroll_after_id = None
        if not (self.is_selecting or self.is_dragging_fill or self.is_dragging_ref):
            return
        if not self._last_drag_xy or not self.winfo_exists():
            return
        ex, ey = self._last_drag_xy
        vw = max(100, self.winfo_width())
        vh = max(100, self.winfo_height())
        scrolled = False

        if ex > vw - 24:
            self.xview_scroll(2, "units")
            scrolled = True
        elif ex < self.header_col_width + 18 and self.canvasx(0) > 0:
            self.xview_scroll(-2, "units")
            scrolled = True

        if ey > vh - 24:
            self.yview_scroll(2, "units")
            scrolled = True
        elif ey < self.header_row_height + 18 and self.canvasy(0) > 0:
            self.yview_scroll(-2, "units")
            scrolled = True

        if scrolled:
            cx = self.canvasx(ex)
            cy = self.canvasy(ey)
            row = max(0, min(self.total_rows - 1, self.canvas_y_to_row(cy)))
            col = max(0, min(self.total_cols - 1, self.x_to_col(int(cx))))
            if self.is_dragging_fill:
                self._fill_drag_moved = True
                self.fill_current_cell = (row, col)
                self._fast_or_full_redraw()
            elif self.is_selecting:
                if self.select_mode == "col":
                    self.sel_end = (self.total_rows - 1, col)
                elif self.select_mode == "row":
                    self.sel_end = (row, self.total_cols - 1)
                else:
                    self.sel_end = (row, col)
                self._notify_select()
                self._fast_or_full_redraw()
            self._auto_scroll_after_id = self.after(45, self._perform_edge_auto_scroll)

    def _on_b1_release(self, event):
        self._cancel_edge_auto_scroll()
        self.resizing_col = None
        self.resizing_row = None
        self.is_selecting = False
        self.select_mode = "cell"

        if self.is_dragging_fill:
            self.is_dragging_fill = False
            if self._fill_drag_moved and self.fill_start_range and self.fill_current_cell:
                self._execute_fill(self.fill_start_range, self.fill_current_cell)
            self._fill_drag_moved = False
            self.fill_start_range = None
            self.fill_current_cell = None
            self.redraw()
            return

        if self.is_dragging_ref:
            self.is_dragging_ref = False
            self.ref_start_cell = None
            self._ref_token_start_idx = None
            if self.editor_entry:
                self.editor_entry.focus_set()
            return

    def _execute_fill(self, start_range: Tuple[Tuple[int, int], Tuple[int, int]], target_cell: Tuple[int, int]):
        """Perform smart auto-fill or formula extrapolation when drag-filling."""
        (min_r, min_c), (max_r, max_c) = start_range
        tgt_r, tgt_c = target_cell

        old_cells = {}
        new_cells = {}

        if tgt_r > max_r:
            h = max_r - min_r + 1
            for c in range(min_c, max_c + 1):
                raws = [self.engine.get_raw(r, c) for r in range(min_r, max_r + 1)]
                has_formula = any(isinstance(s, str) and s.startswith("=") for s in raws)
                vals = [self.engine.get_value(r, c) for r in range(min_r, max_r + 1)]
                num_vals = []
                for v in vals:
                    if isinstance(v, bool):
                        num_vals.append(None)
                    else:
                        try:
                            fv = float(v) if v != "" and v is not None else None
                            num_vals.append(fv if fv is not None and math.isfinite(fv) else None)
                        except (ValueError, TypeError):
                            num_vals.append(None)

                is_numeric_series = (not has_formula) and len(num_vals) >= 2 and all(v is not None for v in num_vals)
                if is_numeric_series:
                    step = (num_vals[-1] - num_vals[0]) / (len(num_vals) - 1)
                    for r in range(max_r + 1, tgt_r + 1):
                        delta_steps = r - max_r
                        new_num = num_vals[-1] + step * delta_steps
                        val_str = str(int(new_num)) if new_num.is_integer() else f"{new_num:.2f}"
                        old_cells[(r, c)] = self.engine.get_raw(r, c)
                        new_cells[(r, c)] = val_str
                        self.engine.set_cell(r, c, val_str)
                else:
                    for r in range(max_r + 1, tgt_r + 1):
                        src_r = min_r + ((r - max_r - 1) % h)
                        raw_src = self.engine.get_raw(src_r, c)
                        dr = r - src_r
                        shifted = shift_formula_references(raw_src, dr, 0) if raw_src.startswith("=") else raw_src
                        old_cells[(r, c)] = self.engine.get_raw(r, c)
                        new_cells[(r, c)] = shifted
                        self.engine.set_cell(r, c, shifted)

            self.sel_end = (tgt_r, max_c)

        elif tgt_c > max_c:
            w = max_c - min_c + 1
            for r in range(min_r, max_r + 1):
                raws = [self.engine.get_raw(r, c) for c in range(min_c, max_c + 1)]
                has_formula = any(isinstance(s, str) and s.startswith("=") for s in raws)
                vals = [self.engine.get_value(r, c) for c in range(min_c, max_c + 1)]
                num_vals = []
                for v in vals:
                    if isinstance(v, bool):
                        num_vals.append(None)
                    else:
                        try:
                            fv = float(v) if v != "" and v is not None else None
                            num_vals.append(fv if fv is not None and math.isfinite(fv) else None)
                        except (ValueError, TypeError):
                            num_vals.append(None)

                is_numeric_series = (not has_formula) and len(num_vals) >= 2 and all(v is not None for v in num_vals)
                if is_numeric_series:
                    step = (num_vals[-1] - num_vals[0]) / (len(num_vals) - 1)
                    for c in range(max_c + 1, tgt_c + 1):
                        delta_steps = c - max_c
                        new_num = num_vals[-1] + step * delta_steps
                        val_str = str(int(new_num)) if new_num.is_integer() else f"{new_num:.2f}"
                        old_cells[(r, c)] = self.engine.get_raw(r, c)
                        new_cells[(r, c)] = val_str
                        self.engine.set_cell(r, c, val_str)
                else:
                    for c in range(max_c + 1, tgt_c + 1):
                        src_c = min_c + ((c - max_c - 1) % w)
                        raw_src = self.engine.get_raw(r, src_c)
                        dc = c - src_c
                        shifted = shift_formula_references(raw_src, 0, dc) if raw_src.startswith("=") else raw_src
                        old_cells[(r, c)] = self.engine.get_raw(r, c)
                        new_cells[(r, c)] = shifted
                        self.engine.set_cell(r, c, shifted)

            self.sel_end = (max_r, tgt_c)

        if old_cells:
            self._save_undo_state({"type": "batch_cells", "old_cells": old_cells, "new_cells": new_cells})
            self.engine.recalculate_all()
            self.recompute_bounds()
            self.redraw()
            self._notify_select()
            if self.on_modified_cb:
                self.on_modified_cb()

    def _auto_fill_column_from_selection(self) -> bool:
        """Auto-fill formula or values downward to match adjacent/referenced populated column extent."""
        (min_r, min_c), (max_r, max_c) = self.get_selected_range()
        has_content = any(
            str(self.engine.get_raw(r, c)).strip() != ""
            for r in range(min_r, max_r + 1)
            for c in range(min_c, max_c + 1)
        )
        if not has_content:
            return False

        def _contiguous_end(col_idx: int) -> int:
            if not (0 <= col_idx < self.total_cols):
                return max_r
            has_at_max = str(self.engine.get_raw(max_r, col_idx)).strip() != ""
            has_at_next = (max_r + 1 < self.total_rows) and (str(self.engine.get_raw(max_r + 1, col_idx)).strip() != "")
            if not (has_at_max or has_at_next):
                return max_r
            end_r = max_r
            r = max_r + 1
            while r < self.total_rows and str(self.engine.get_raw(r, col_idx)).strip() != "":
                end_r = r
                r += 1
            return end_r

        # Collect columns referenced by formulas in selection (e.g. A1 in =A1*2 or $D:$D)
        ref_cols: List[int] = []
        for r in range(min_r, max_r + 1):
            for c in range(min_c, max_c + 1):
                raw = str(self.engine.get_raw(r, c))
                if raw.startswith("="):
                    cleaned = re.sub(r'"[^"]*"', "", raw[1:])
                    for m in re.finditer(r"\$?([A-Za-z]{1,3})\$?[0-9]+", cleaned):
                        try:
                            ci = col_letter_to_index(m.group(1))
                            if 0 <= ci < self.total_cols and not (min_c <= ci <= max_c) and ci not in ref_cols:
                                ref_cols.append(ci)
                        except Exception:
                            pass
                    for m in re.finditer(r"(?<![A-Za-z0-9_])\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![A-Za-z0-9_])", cleaned):
                        try:
                            ci1 = col_letter_to_index(m.group(1))
                            ci2 = col_letter_to_index(m.group(2))
                            for ci in range(min(ci1, ci2), max(ci1, ci2) + 1):
                                if 0 <= ci < self.total_cols and not (min_c <= ci <= max_c) and ci not in ref_cols:
                                    ref_cols.append(ci)
                        except Exception:
                            pass

        adj_cols = [c for c in (min_c - 1, max_c + 1) if 0 <= c < self.total_cols]
        check_cols = []
        for c in adj_cols + ref_cols:
            if c not in check_cols:
                check_cols.append(c)

        contig_candidates = [end_r for c in check_cols for end_r in (_contiguous_end(c),) if end_r > max_r]
        if contig_candidates:
            target_r = max(contig_candidates)
        else:
            col_candidates = [
                r for (r, c), v in self.engine.raw_cells.items()
                if r > max_r and c in check_cols and str(v).strip() != ""
            ]
            if col_candidates:
                target_r = max(col_candidates)
            else:
                sheet_candidates = [
                    r for (r, c), v in self.engine.raw_cells.items()
                    if r > max_r and str(v).strip() != ""
                ]
                target_r = max(sheet_candidates) if sheet_candidates else max_r

        if target_r <= max_r:
            return False

        self._execute_fill(((min_r, min_c), (max_r, max_c)), (target_r, max_c))
        if hasattr(self.tab_owner, "_notify_status"):
            self.tab_owner._notify_status(f"Auto-filled selection down to Row {target_r + 1}")
        return True

    def _snapshot_styles(self) -> Dict[Tuple[int, int], Dict[str, Any]]:
        """Return a shallow-per-cell copy of engine cell_styles for Undo/Redo isolation."""
        return {k: dict(v) for k, v in self.engine.cell_styles.items()}

    def _toggle_bool_style(self, key: str) -> None:
        (min_r, min_c), (max_r, max_c) = self.get_selected_range()
        old_styles = self._snapshot_styles()
        new_val = not bool(self.engine.cell_styles.get((min_r, min_c), {}).get(key, False))
        for r in range(min_r, max_r + 1):
            for c in range(min_c, max_c + 1):
                st = dict(self.engine.cell_styles.get((r, c), {}))
                st[key] = new_val
                self.engine.cell_styles[(r, c)] = st
        self._save_undo_state({"type": "styles", "old_styles": old_styles, "new_styles": self._snapshot_styles()})
        self.redraw()
        if self.on_modified_cb:
            self.on_modified_cb()

    def _set_style_attr_selection(self, key: str, value: Any) -> None:
        (min_r, min_c), (max_r, max_c) = self.get_selected_range()
        old_styles = self._snapshot_styles()
        for r in range(min_r, max_r + 1):
            for c in range(min_c, max_c + 1):
                st = dict(self.engine.cell_styles.get((r, c), {}))
                if value is None:
                    st.pop(key, None)
                    if st:
                        self.engine.cell_styles[(r, c)] = st
                    else:
                        self.engine.cell_styles.pop((r, c), None)
                else:
                    st[key] = value
                    self.engine.cell_styles[(r, c)] = st
        self._save_undo_state({"type": "styles", "old_styles": old_styles, "new_styles": self._snapshot_styles()})
        self.redraw()
        if self.on_modified_cb:
            self.on_modified_cb()

    def toggle_bold_selection(self):
        """Toggle bold font on selected cells."""
        self._toggle_bool_style("bold")

    def toggle_italic_selection(self):
        """Toggle italic font on selected cells."""
        self._toggle_bool_style("italic")

    def toggle_underline_selection(self):
        """Toggle underline font on selected cells."""
        self._toggle_bool_style("underline")

    def set_cell_bg_color(self, hex_color: Optional[str]):
        """Set or clear (when None) fill/highlight color on selected cells."""
        norm = _normalize_hex_color(hex_color) if hex_color is not None else None
        self._set_style_attr_selection("bg", norm)

    def set_cell_fg_color(self, hex_color: Optional[str]):
        """Set or reset (when None) font color on selected cells."""
        norm = _normalize_hex_color(hex_color) if hex_color is not None else None
        self._set_style_attr_selection("fg", norm)

    def clear_formatting_selection(self):
        """Remove all visual, numeric, alignment, and font styling from selected cells."""
        (min_r, min_c), (max_r, max_c) = self.get_selected_range()
        old_styles = self._snapshot_styles()
        changed = False
        for r in range(min_r, max_r + 1):
            for c in range(min_c, max_c + 1):
                if (r, c) in self.engine.cell_styles:
                    self.engine.cell_styles.pop((r, c), None)
                    changed = True
        if changed:
            self._save_undo_state({"type": "styles", "old_styles": old_styles, "new_styles": self._snapshot_styles()})
            self.redraw()
            if self.on_modified_cb:
                self.on_modified_cb()

    def format_selection(self, fmt: str):
        """Apply number format (currency, percent, fixed2, general) to selection."""
        self._set_style_attr_selection("format", fmt)

    def set_alignment(self, align: Optional[str]):
        """Apply alignment (left, center, right, or auto/None) to selection."""
        norm = align if align in ("left", "center", "right") else None
        self._set_style_attr_selection("align", norm)

    def _on_double_click(self, event):
        cx = self.canvasx(event.x)
        cy = self.canvasy(event.y)
        vx0 = self.canvasx(0)
        vy0 = self.canvasy(0)
        in_corner = (cx <= vx0 + self.header_col_width and cy <= vy0 + self.header_row_height)

        # 0. Fill handle or selection bottom edge double-click -> auto-fill down column
        if not in_corner and (self._is_on_fill_handle(cx, cy) or self._is_on_selection_bottom_edge(cx, cy)):
            if self.is_editing:
                self.commit_inline_edit()
            self.is_dragging_fill = False
            self._fill_drag_moved = False
            self.fill_start_range = None
            self.fill_current_cell = None
            self._auto_fill_column_from_selection()
            return "break"

        # Double click column divider -> auto-fit column width
        divider_col = None if in_corner else self._get_divider_col_at_x(cx)
        if not in_corner and cy <= vy0 + self.header_row_height and cx > vx0 + self.header_col_width and divider_col is not None:
            self._autofit_column_width(divider_col)
            return

        # Double click row divider -> auto-fit row height
        divider_row = None if in_corner else self._get_divider_row_at_y(cy)
        if not in_corner and cx <= vx0 + self.header_col_width and cy > vy0 + self.header_row_height and divider_row is not None:
            self._autofit_row_height(divider_row)
            return

        if in_corner or cx < vx0 + self.header_col_width or cy < vy0 + self.header_row_height:
            return

        row = self.canvas_y_to_row(cy)
        col = self.x_to_col(int(cx))
        if row >= 0 and col >= 0:
            self.active_cell = (row, col)
            self.sel_start = (row, col)
            self.sel_end = (row, col)
            self.start_inline_edit()

    def _autofit_column_width(self, col: int):
        """Calculate optimal column width based on content."""
        max_chars = len(col_index_to_letter(col))
        for r in range(self.total_rows):
            val = self.engine.get_value(r, col)
            if val != "" and val is not None:
                max_chars = max(max_chars, len(str(val)))
        ideal_w = max(60, min(360, max_chars * 9 + 26))
        self.col_widths[col] = ideal_w
        self.recompute_bounds()
        self.redraw()

    def _autofit_row_height(self, row: int):
        """Auto-fit row height based on content or wrap lines."""
        self.row_heights.pop(row, None)
        req_h = self.get_row_height(row)
        self.set_row_height(row, req_h)

    def autofit_all_columns(self):
        """Auto-fit all column widths across the sheet."""
        for c in range(self.total_cols):
            self._autofit_column_width(c)

    def autofit_all_rows(self):
        """Auto-fit all row heights across the sheet."""
        self.row_heights.clear()
        self.recompute_bounds()
        self.redraw()

    # -------------------------------------------------------------------------
    # Keyboard Navigation Matrix & Jumps
    # -------------------------------------------------------------------------

    def _move_active(self, dr: int, dc: int, extend_selection: bool = False):
        """Step active cell or extend selection (Shift+Arrow) smoothly."""
        if self.is_editing:
            self.commit_inline_edit()

        if extend_selection:
            er, ec = self.sel_end
            new_r = max(0, min(self.total_rows - 1, er + dr))
            new_c = max(0, min(self.total_cols - 1, ec + dc))
            self.sel_end = (new_r, new_c)
            self._ensure_cell_visible(new_r, new_c)
        else:
            r, c = self.active_cell
            new_r = max(0, min(self.total_rows - 1, r + dr))
            new_c = max(0, min(self.total_cols - 1, c + dc))
            self.active_cell = (new_r, new_c)
            self.sel_start = (new_r, new_c)
            self.sel_end = (new_r, new_c)
            self._ensure_cell_visible(new_r, new_c)

        self._notify_select()
        self._fast_or_full_redraw()

    def _find_jump_target(self, start_r: int, start_c: int, dr: int, dc: int) -> Tuple[int, int]:
        """Excel-standard Ctrl+Arrow section boundary and gap jump logic."""
        r, c = start_r, start_c
        next_r, next_c = r + dr, c + dc
        if not (0 <= next_r < self.total_rows and 0 <= next_c < self.total_cols):
            return (r, c)

        curr_has_val = bool(str(self.engine.get_raw(r, c)).strip())
        next_has_val = bool(str(self.engine.get_raw(next_r, next_c)).strip())

        if curr_has_val and next_has_val:
            # Inside contiguous block: advance to end of block
            while 0 <= r + dr < self.total_rows and 0 <= c + dc < self.total_cols:
                if not str(self.engine.get_raw(r + dr, c + dc)).strip():
                    break
                r += dr
                c += dc
            return (r, c)
        else:
            # In empty space or block boundary: jump to first populated cell or boundary
            while 0 <= r + dr < self.total_rows and 0 <= c + dc < self.total_cols:
                r += dr
                c += dc
                if str(self.engine.get_raw(r, c)).strip():
                    return (r, c)

            # Fallback to sheet bounds
            if dr > 0:
                pop_rows = [pr for (pr, pc) in self.engine.raw_cells.keys() if pc == c and self.engine.raw_cells[(pr, pc)].strip()]
                return (max(pop_rows), c) if pop_rows and max(pop_rows) > start_r else (self.total_rows - 1, c)
            elif dr < 0:
                pop_rows = [pr for (pr, pc) in self.engine.raw_cells.keys() if pc == c and self.engine.raw_cells[(pr, pc)].strip()]
                return (min(pop_rows), c) if pop_rows and min(pop_rows) < start_r else (0, c)
            elif dc > 0:
                pop_cols = [pc for (pr, pc) in self.engine.raw_cells.keys() if pr == r and self.engine.raw_cells[(pr, pc)].strip()]
                return (r, max(pop_cols)) if pop_cols and max(pop_cols) > start_c else (r, self.total_cols - 1)
            elif dc < 0:
                pop_cols = [pc for (pr, pc) in self.engine.raw_cells.keys() if pr == r and self.engine.raw_cells[(pr, pc)].strip()]
                return (r, min(pop_cols)) if pop_cols and min(pop_cols) < start_c else (r, 0)
            return (r, c)

    def _move_jump(self, dr: int, dc: int, extend_selection: bool = False):
        """Execute Ctrl+Arrow jump across sections or Ctrl+Shift+Arrow jump selection."""
        if self.is_editing:
            self.commit_inline_edit()
        if extend_selection:
            target = self._find_jump_target(self.sel_end[0], self.sel_end[1], dr, dc)
            self.sel_end = target
            self._ensure_cell_visible(target[0], target[1])
        else:
            target = self._find_jump_target(self.active_cell[0], self.active_cell[1], dr, dc)
            self.active_cell = target
            self.sel_start = target
            self.sel_end = target
            self._ensure_cell_visible(target[0], target[1])
        self._notify_select()
        self._fast_or_full_redraw()

    def _on_select_row_shortcut(self, event):
        """Shift+Space: Select full row(s) horizontally."""
        (min_r, _), (max_r, _) = self.get_selected_range()
        self.sel_start = (min_r, 0)
        self.sel_end = (max_r, self.total_cols - 1)
        self._notify_select()
        self._fast_or_full_redraw()
        return "break"

    def _on_select_col_shortcut(self, event):
        """Ctrl+Space: Select full column(s) vertically."""
        (_, min_c), (_, max_c) = self.get_selected_range()
        self.sel_start = (0, min_c)
        self.sel_end = (self.total_rows - 1, max_c)
        self._notify_select()
        self._fast_or_full_redraw()
        return "break"

    def _on_home_key(self, event):
        if self.is_editing:
            return
        r, _ = self.active_cell
        extend = bool(event.state & 0x0001)
        if extend:
            self.sel_end = (self.sel_end[0], 0)
            self._ensure_cell_visible(self.sel_end[0], 0)
        else:
            self.active_cell = (r, 0)
            self.sel_start = (r, 0)
            self.sel_end = (r, 0)
            self._ensure_cell_visible(r, 0)
        self._notify_select()
        self._fast_or_full_redraw()
        return "break"

    def _on_ctrl_home_key(self, event):
        if self.is_editing:
            return
        extend = bool(event.state & 0x0001)
        if extend:
            self.sel_end = (0, 0)
            self._ensure_cell_visible(0, 0)
        else:
            self.active_cell = (0, 0)
            self.sel_start = (0, 0)
            self.sel_end = (0, 0)
            self._ensure_cell_visible(0, 0)
        self._notify_select()
        self._fast_or_full_redraw()
        return "break"

    def _on_ctrl_end_key(self, event):
        if self.is_editing:
            return
        populated = list(self.engine.raw_cells.keys())
        max_r = max((r for r, c in populated), default=0)
        max_c = max((c for r, c in populated), default=0)
        extend = bool(event.state & 0x0001)
        if extend:
            self.sel_end = (max_r, max_c)
            self._ensure_cell_visible(max_r, max_c)
        else:
            self.active_cell = (max_r, max_c)
            self.sel_start = (max_r, max_c)
            self.sel_end = (max_r, max_c)
            self._ensure_cell_visible(max_r, max_c)
        self._notify_select()
        self._fast_or_full_redraw()
        return "break"

    def _on_page_up(self, event):
        if self.is_editing:
            return
        extend = bool(event.state & 0x0001)
        self._move_active(-20, 0, extend)
        return "break"

    def _on_page_down(self, event):
        if self.is_editing:
            return
        extend = bool(event.state & 0x0001)
        self._move_active(20, 0, extend)
        return "break"

    def _advance_in_selection_or_grid(self, dr: int, dc: int):
        """Advance active cell within multi-cell selection (Excel Enter/Tab cycling) or step on grid."""
        if self.is_editing:
            self.commit_inline_edit()
        (min_r, min_c), (max_r, max_c) = self.get_selected_range()
        if max_r > min_r or max_c > min_c:
            r, c = self.active_cell
            r = max(min_r, min(max_r, r))
            c = max(min_c, min(max_c, c))
            if dr > 0:
                r += 1
                if r > max_r:
                    r = min_r
                    c = min_c if c + 1 > max_c else c + 1
            elif dr < 0:
                r -= 1
                if r < min_r:
                    r = max_r
                    c = max_c if c - 1 < min_c else c - 1
            elif dc > 0:
                c += 1
                if c > max_c:
                    c = min_c
                    r = min_r if r + 1 > max_r else r + 1
            elif dc < 0:
                c -= 1
                if c < min_c:
                    c = max_c
                    r = max_r if r - 1 < min_r else r - 1
            self.active_cell = (r, c)
            self._ensure_cell_visible(r, c)
            self._notify_select()
            self._fast_or_full_redraw()
        else:
            self._move_active(dr, dc)

    def _on_tab_key(self, event):
        self._advance_in_selection_or_grid(0, 1)
        return "break"

    def _on_shift_tab_key(self, event):
        self._advance_in_selection_or_grid(0, -1)
        return "break"

    def _on_return_key(self, event):
        if self.is_editing:
            self.commit_inline_edit()
        self._advance_in_selection_or_grid(1, 0)
        return "break"

    def _on_shift_return_key(self, event):
        if self.is_editing:
            self.commit_inline_edit()
        self._advance_in_selection_or_grid(-1, 0)
        return "break"

    def fill_down_selection(self):
        """Copy top row of selection (or row above active cell) downward (Ctrl+D)."""
        (min_r, min_c), (max_r, max_c) = self.get_selected_range()
        if max_r == min_r:
            if min_r == 0:
                return
            src_r = min_r - 1
            dst_rows = range(min_r, min_r + 1)
        else:
            src_r = min_r
            dst_rows = range(min_r + 1, max_r + 1)

        old_cells: Dict[Tuple[int, int], str] = {}
        new_cells: Dict[Tuple[int, int], str] = {}
        for r in dst_rows:
            dr = r - src_r
            for c in range(min_c, max_c + 1):
                raw_src = self.engine.get_raw(src_r, c)
                shifted = shift_formula_references(raw_src, dr, 0) if raw_src.startswith("=") else raw_src
                old_cells[(r, c)] = self.engine.get_raw(r, c)
                new_cells[(r, c)] = shifted
                self.engine.set_cell(r, c, shifted)

        if old_cells:
            self._save_undo_state({"type": "batch_cells", "old_cells": old_cells, "new_cells": new_cells})
            self.engine.recalculate_all()
            self.recompute_bounds()
            self.redraw()
            self._notify_select()
            if self.on_modified_cb:
                self.on_modified_cb()

    def fill_right_selection(self):
        """Copy leftmost column of selection (or left neighbor) rightward (Ctrl+R)."""
        (min_r, min_c), (max_r, max_c) = self.get_selected_range()
        if max_c == min_c:
            if min_c == 0:
                return
            src_c = min_c - 1
            dst_cols = range(min_c, min_c + 1)
        else:
            src_c = min_c
            dst_cols = range(min_c + 1, max_c + 1)

        old_cells: Dict[Tuple[int, int], str] = {}
        new_cells: Dict[Tuple[int, int], str] = {}
        for c in dst_cols:
            dc = c - src_c
            for r in range(min_r, max_r + 1):
                raw_src = self.engine.get_raw(r, src_c)
                shifted = shift_formula_references(raw_src, 0, dc) if raw_src.startswith("=") else raw_src
                old_cells[(r, c)] = self.engine.get_raw(r, c)
                new_cells[(r, c)] = shifted
                self.engine.set_cell(r, c, shifted)

        if old_cells:
            self._save_undo_state({"type": "batch_cells", "old_cells": old_cells, "new_cells": new_cells})
            self.engine.recalculate_all()
            self.recompute_bounds()
            self.redraw()
            self._notify_select()
            if self.on_modified_cb:
                self.on_modified_cb()

    def insert_today_date(self):
        """Insert today's ISO date into the active cell or open editor (Ctrl+;)."""
        today_str = datetime.date.today().isoformat()
        if self.is_editing and self.editor_entry:
            if isinstance(self.editor_entry, tk.Text):
                self.editor_entry.insert(tk.INSERT, today_str)
            else:
                self.editor_entry.insert(tk.INSERT, today_str)
            self._on_editor_change()
            return
        r, c = self.active_cell
        old_val = self.engine.get_raw(r, c)
        self._save_undo_state({"type": "set_cell", "r": r, "c": c, "old": old_val, "new": today_str})
        self.engine.set_cell(r, c, today_str)
        self.engine.recalculate_all()
        self.recompute_bounds()
        self.redraw()
        self._notify_select()
        if self.on_modified_cb:
            self.on_modified_cb()

    def _on_key_press(self, event):
        """Typing a printable character begins editing active cell, ignoring Ctrl/Alt shortcuts."""
        if self.is_editing:
            return
        # Guard against Ctrl / Alt modifier chords
        if event.state & 0x0004 or event.state & 0x20000:
            return
        if event.char and event.char.isprintable() and ord(event.char) >= 32:
            self.start_inline_edit(initial_text=event.char)
            return "break"

    def _ensure_cell_visible(self, row: int, col: int):
        """Scroll canvas viewport if necessary to keep cell in view."""
        vx0 = self.canvasx(0)
        vy0 = self.canvasy(0)
        vw = max(600, self.winfo_width())
        vh = max(400, self.winfo_height())

        cx = self.col_to_x(col)
        cw = self.get_col_width(col)
        cy = self.row_to_y(row)
        ch = self.get_row_height(row)

        if cx + cw > vx0 + vw:
            self.xview_moveto((cx + cw - vw + 40) / (self.col_to_x(self.total_cols) + 100))
        elif cx < vx0 + self.header_col_width:
            self.xview_moveto(max(0, cx - self.header_col_width - 20) / (self.col_to_x(self.total_cols) + 100))

        top_margin = self.header_row_height
        if self.freeze_top_row and row > 0:
            top_margin += self.get_row_height(0)

        if cy + ch > vy0 + vh:
            self.yview_moveto((cy + ch - vh + 40) / (self.row_to_y(self.total_rows) + 100))
        elif cy < vy0 + top_margin:
            self.yview_moveto(max(0, cy - top_margin - 20) / (self.row_to_y(self.total_rows) + 100))

    # -------------------------------------------------------------------------
    # Inline Cell Editor Management (Expandable Multi-line & Alt+Enter)
    # -------------------------------------------------------------------------

    def start_inline_edit(self, initial_text: Optional[str] = None):
        """Launch overlay editor (multi-line Text or single-line Entry) on active cell."""
        if self.is_editing:
            return
        r, c = self.active_cell
        raw_val = self.engine.get_raw(r, c)
        edit_text = initial_text if initial_text is not None else raw_val

        x = self.col_to_x(c)
        if r == 0 and self.freeze_top_row and self.canvasy(0) > 0:
            y = self.canvasy(0) + self.header_row_height
        else:
            y = self.row_to_y(r)
        w = self.get_col_width(c)
        h = self.get_row_height(r)
        self._editor_base_size = (w, h)

        st = self.engine.cell_styles.get((r, c), {})
        default_wrap = getattr(self.tab_owner, "default_wrap", False)
        is_wrap = st.get("wrap", False) or default_wrap
        is_multiline = is_wrap or ("\n" in edit_text) or len(edit_text) > 60

        f_size = max(8, int(9 * self.zoom_factor))
        f_weight = "bold" if st.get("bold", False) else "normal"
        font_spec = ("Segoe UI", f_size, f_weight)

        def _on_editor_tab(e):
            if self._accept_formula_autocomplete():
                return "break"
            self.commit_inline_edit(move_right=True)
            return "break"

        if is_multiline:
            box_w = max(w + 1, 240)
            box_h = max(h + 1, 75)
            self.editor_entry = tk.Text(
                self, font=font_spec, wrap="word", relief=tk.SOLID, bd=1,
                padx=4, pady=3, bg="#ffffff", fg="#000000"
            )
            self.editor_entry.insert("1.0", edit_text)
            if initial_text is None:
                self.editor_entry.tag_add("sel", "1.0", "end")
            else:
                self.editor_entry.mark_set("insert", "end")

            self.create_window(x, y, window=self.editor_entry, width=box_w, height=box_h, anchor="nw", tags="editor_win")
            self.editor_entry.focus_set()
            self.is_editing = True

            def _insert_newline(e):
                self.editor_entry.insert(tk.INSERT, "\n")
                cell_st = dict(self.engine.cell_styles.get((r, c), {}))
                cell_st["wrap"] = True
                self.engine.cell_styles[(r, c)] = cell_st
                self._on_editor_change()
                return "break"

            self.editor_entry.bind("<Alt-Return>", _insert_newline)
            self.editor_entry.bind("<Return>", lambda e: (self.commit_inline_edit(move_down=True), "break")[1])
            self.editor_entry.bind("<Shift-Return>", lambda e: (self.commit_inline_edit(move_up=True), "break")[1])
            self.editor_entry.bind("<Tab>", _on_editor_tab)
            self.editor_entry.bind("<ISO_Left_Tab>", lambda e: (self.commit_inline_edit(move_left=True), "break")[1])
            self.editor_entry.bind("<Shift-Tab>", lambda e: (self.commit_inline_edit(move_left=True), "break")[1])
            self.editor_entry.bind("<Escape>", lambda e: (self.cancel_inline_edit(), "break")[1])
            self.editor_entry.bind("<KeyRelease>", lambda e: self._on_editor_change())
        else:
            self.editor_entry = ttk.Entry(self, font=font_spec)
            self.editor_entry.insert(0, edit_text)
            if initial_text is None:
                self.editor_entry.select_range(0, tk.END)
            else:
                self.editor_entry.icursor(tk.END)

            self.create_window(x, y, window=self.editor_entry, width=w + 1, height=h + 1, anchor="nw", tags="editor_win")
            self.editor_entry.focus_set()
            self.is_editing = True

            def _on_entry_up(e):
                if not self._is_expecting_formula_ref():
                    self.commit_inline_edit(move_up=True)
                    return "break"

            def _on_entry_down(e):
                if not self._is_expecting_formula_ref():
                    self.commit_inline_edit(move_down=True)
                    return "break"

            def _convert_to_multiline(e):
                cur_val = self.editor_entry.get()
                pos = self.editor_entry.index(tk.INSERT)
                cur_val = cur_val[:pos] + "\n" + cur_val[pos:]
                self._cleanup_editor()
                cell_st = dict(self.engine.cell_styles.get((r, c), {}))
                cell_st["wrap"] = True
                self.engine.cell_styles[(r, c)] = cell_st
                self.start_inline_edit(initial_text=cur_val)
                return "break"

            self.editor_entry.bind("<Alt-Return>", _convert_to_multiline)
            self.editor_entry.bind("<Return>", lambda e: (self.commit_inline_edit(move_down=True), "break")[1])
            self.editor_entry.bind("<Shift-Return>", lambda e: (self.commit_inline_edit(move_up=True), "break")[1])
            self.editor_entry.bind("<Tab>", _on_editor_tab)
            self.editor_entry.bind("<ISO_Left_Tab>", lambda e: (self.commit_inline_edit(move_left=True), "break")[1])
            self.editor_entry.bind("<Shift-Tab>", lambda e: (self.commit_inline_edit(move_left=True), "break")[1])
            self.editor_entry.bind("<Up>", _on_entry_up)
            self.editor_entry.bind("<Down>", _on_entry_down)
            self.editor_entry.bind("<Escape>", lambda e: (self.cancel_inline_edit(), "break")[1])
            self.editor_entry.bind("<KeyRelease>", lambda e: self._on_editor_change())

        self._refresh_editing_overlays()

    def _get_editor_text(self) -> str:
        if not self.editor_entry:
            return ""
        if isinstance(self.editor_entry, tk.Text):
            return self.editor_entry.get("1.0", "end-1c")
        return self.editor_entry.get()

    def _refresh_editing_overlays(self):
        """Auto-expand editor window, draw formula ref highlights, and refresh autocomplete."""
        if not self.is_editing or not self.editor_entry:
            return
        text = self._get_editor_text()
        base_w, base_h = self._editor_base_size
        r, c = self.active_cell
        st = self.engine.cell_styles.get((r, c), {})
        f_size = max(8, int(9 * self.zoom_factor))
        f_weight = "bold" if st.get("bold", False) else "normal"

        if self.find_withtag("editor_win"):
            if r == 0 and self.freeze_top_row:
                target_y = (self.canvasy(0) + self.header_row_height) if self.canvasy(0) > 0 else self.row_to_y(0)
                self.coords("editor_win", self.col_to_x(c), target_y)
            if isinstance(self.editor_entry, tk.Text):
                line_count = max(3, text.count("\n") + 1 + sum(max(0, len(ln) // 36) for ln in text.split("\n")))
                new_h = min(240, max(base_h + 1, 75, line_count * 18 + 14))
                self.itemconfig("editor_win", height=new_h)
            else:
                measured_w = self._get_font("Segoe UI", f_size, f_weight).measure(text) + 28
                new_w = max(base_w + 1, min(480, measured_w))
                self.itemconfig("editor_win", width=new_w)
            self.tag_raise("editor_win")

        self._draw_formula_ref_highlights(text)
        self._update_formula_autocomplete()

    def _on_editor_change(self):
        """Sync live typing to parent formula bar, auto-size editor, and update formula helpers."""
        if self.editor_entry and self.on_cell_select_cb:
            text = self._get_editor_text()
            self.on_cell_select_cb(self.active_cell, text, in_editor=True)
        self._refresh_editing_overlays()

    def _draw_formula_ref_highlights(self, formula_text: str):
        """Highlight cell, range, whole-column, and whole-row references parsed from active formula."""
        self.delete("formula_ref_hl")
        if not isinstance(formula_text, str) or not formula_text.startswith("="):
            return

        colors = ["#2563eb", "#d97706", "#059669", "#dc2626", "#7c3aed"]
        cleaned = re.sub(r'"[^"]*"', lambda m: " " * len(m.group(0)), formula_text[1:])
        seen: Set[Tuple[int, int, int, int]] = set()
        color_idx = 0

        def _add_hl(min_r: int, min_c: int, max_r: int, max_c: int):
            nonlocal color_idx
            if not (0 <= min_r < self.total_rows and 0 <= max_r < self.total_rows and 0 <= min_c < self.total_cols and 0 <= max_c < self.total_cols):
                return
            key = (min_r, min_c, max_r, max_c)
            if key in seen:
                return
            seen.add(key)
            x1 = self.col_to_x(min_c)
            y1 = self.row_to_y(min_r)
            x2 = self.col_to_x(max_c) + self.get_col_width(max_c)
            y2 = self.row_to_y(max_r) + self.get_row_height(max_r)
            col_hex = colors[color_idx % len(colors)]
            color_idx += 1
            self.create_rectangle(
                x1 + 1, y1 + 1, x2 - 1, y2 - 1,
                fill="", outline=col_hex, width=2, dash=(4, 2), tags="formula_ref_hl"
            )

        for m in re.finditer(r"(?<![A-Za-z0-9_])\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)(?::\$?([A-Za-z]{1,3})\$?([1-9][0-9]*))?(?![A-Za-z0-9_(])", cleaned):
            try:
                c1 = col_letter_to_index(m.group(1))
                r1 = int(m.group(2)) - 1
                if m.group(3) and m.group(4):
                    c2 = col_letter_to_index(m.group(3))
                    r2 = int(m.group(4)) - 1
                else:
                    r2, c2 = r1, c1
                _add_hl(min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2))
            except Exception:
                pass

        pop_max_r = max((r for (r, _c) in self.engine.raw_cells.keys()), default=15)
        pop_max_c = max((c for (_r, c) in self.engine.raw_cells.keys()), default=10)
        hl_max_r = min(self.total_rows - 1, max(pop_max_r, 30))
        hl_max_c = min(self.total_cols - 1, max(pop_max_c, 15))

        for m in re.finditer(r"(?<![A-Za-z0-9_])\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![A-Za-z0-9_])", cleaned):
            try:
                c1 = col_letter_to_index(m.group(1))
                c2 = col_letter_to_index(m.group(2))
                _add_hl(0, min(c1, c2), hl_max_r, max(c1, c2))
            except Exception:
                pass

        for m in re.finditer(r"(?<![A-Za-z0-9_])\$?([0-9]+):\$?([0-9]+)(?![A-Za-z0-9_])", cleaned):
            try:
                r1 = int(m.group(1)) - 1
                r2 = int(m.group(2)) - 1
                _add_hl(min(r1, r2), 0, max(r1, r2), hl_max_c)
            except Exception:
                pass

        for hdr_tag in ("frozen_row", "header_row", "header_col", "corner", "editor_win"):
            if self.find_withtag(hdr_tag) and self.find_withtag("formula_ref_hl"):
                self.tag_lower("formula_ref_hl", hdr_tag)
                break

    def _update_formula_autocomplete(self):
        """Show matching formula function popup when typing an identifier inside '=' formulas."""
        if not self.is_editing or not self.editor_entry:
            self._hide_formula_autocomplete()
            return

        if isinstance(self.editor_entry, tk.Text):
            before_cursor = self.editor_entry.get("1.0", tk.INSERT)
        else:
            pos = self.editor_entry.index(tk.INSERT)
            before_cursor = self.editor_entry.get()[:pos]

        if not before_cursor.lstrip().startswith("="):
            self._hide_formula_autocomplete()
            return

        m = re.search(r"(?:^|[=+\-*/,(:\s&<>!])([A-Za-z]+)$", before_cursor)
        if not m:
            self._hide_formula_autocomplete()
            return

        prefix = m.group(1).upper()
        matches = [item for item in self.FORMULA_CATALOG if item[0].startswith(prefix)][:5]
        if matches:
            self._show_formula_autocomplete(matches)
        else:
            self._hide_formula_autocomplete()

    def _show_formula_autocomplete(self, matches: List[Tuple[str, str, str]]):
        """Render non-focus-stealing formula autocomplete callout below the active cell."""
        self._formula_ac_matches = matches
        self._hide_formula_autocomplete(clear_matches=False)
        if not self.winfo_exists():
            return
        try:
            ac_r, ac_c = self.active_cell
            cx = self.col_to_x(ac_c)
            if ac_r == 0 and self.freeze_top_row and self.canvasy(0) > 0:
                cy = self.canvasy(0) + self.header_row_height + self.get_row_height(0)
            else:
                cy = self.row_to_y(ac_r) + self.get_row_height(ac_r)

            vx0 = self.canvasx(0)
            vy0 = self.canvasy(0)
            screen_x = self.winfo_rootx() + int(cx - vx0)
            screen_y = self.winfo_rooty() + int(cy - vy0) + 4

            tw = tk.Toplevel(self)
            tw.wm_overrideredirect(True)
            frame = tk.Frame(tw, bg="#ffffff", highlightbackground="#7c3aed", highlightthickness=1)
            frame.pack(fill=tk.BOTH, expand=True)

            for idx, (fn_name, sig, desc) in enumerate(matches):
                row_bg = "#ede9fe" if idx == 0 else "#ffffff"
                row_fr = tk.Frame(frame, bg=row_bg, cursor="hand2")
                row_fr.pack(fill=tk.X, padx=1, pady=1)
                lbl_fn = tk.Label(row_fr, text=sig, font=("Segoe UI", 9, "bold" if idx == 0 else "normal"),
                                  fg="#4c1d95" if idx == 0 else "#1e293b", bg=row_bg, anchor="w")
                lbl_fn.pack(side=tk.LEFT, padx=(6, 8), pady=2)
                lbl_desc = tk.Label(row_fr, text=desc, font=("Segoe UI", 8),
                                    fg="#64748b", bg=row_bg, anchor="w")
                lbl_desc.pack(side=tk.RIGHT, padx=(4, 6), pady=2)
                for w_clk in (row_fr, lbl_fn, lbl_desc):
                    w_clk.bind("<Button-1>", lambda e, i=idx: self._accept_formula_autocomplete(i))

            hint_lbl = tk.Label(frame, text="Tab: insert function", font=("Segoe UI", 7, "italic"),
                                fg="#7c3aed", bg="#faf5ff", anchor="w", padx=6, pady=1)
            hint_lbl.pack(fill=tk.X)

            tw.update_idletasks()
            tw.wm_geometry(f"+{screen_x}+{screen_y}")
            self._formula_ac_window = tw
        except Exception:
            self._formula_ac_window = None

    def _hide_formula_autocomplete(self, clear_matches: bool = True):
        if clear_matches:
            self._formula_ac_matches = []
        if self._formula_ac_window is not None:
            try:
                self._formula_ac_window.destroy()
            except Exception:
                pass
            self._formula_ac_window = None

    def _accept_formula_autocomplete(self, idx: int = 0) -> bool:
        """Complete active formula function token with selected suggestion and opening parenthesis."""
        if not self._formula_ac_matches or not self.is_editing or not self.editor_entry:
            return False
        if not (0 <= idx < len(self._formula_ac_matches)):
            idx = 0
        fn_name = self._formula_ac_matches[idx][0]

        if isinstance(self.editor_entry, tk.Text):
            before = self.editor_entry.get("1.0", tk.INSERT)
            m = re.search(r"([A-Za-z]+)$", before)
            if not m:
                return False
            prefix_len = len(m.group(1))
            self.editor_entry.delete(f"{tk.INSERT}-{prefix_len}c", tk.INSERT)
            self.editor_entry.insert(tk.INSERT, f"{fn_name}(")
        else:
            full_txt = self.editor_entry.get()
            pos = self.editor_entry.index(tk.INSERT)
            before = full_txt[:pos]
            m = re.search(r"([A-Za-z]+)$", before)
            if not m:
                return False
            start_pos = pos - len(m.group(1))
            new_txt = full_txt[:start_pos] + f"{fn_name}(" + full_txt[pos:]
            self.editor_entry.delete(0, tk.END)
            self.editor_entry.insert(0, new_txt)
            self.editor_entry.icursor(start_pos + len(fn_name) + 1)

        self._hide_formula_autocomplete()
        self._on_editor_change()
        return True

    def commit_inline_edit(self, move_down: bool = False, move_right: bool = False,
                           move_up: bool = False, move_left: bool = False):
        """Commit edited text to FormulaEngine and recalculate."""
        if not self.is_editing or not self.editor_entry:
            return
        if isinstance(self.editor_entry, tk.Text):
            new_val = self.editor_entry.get("1.0", "end-1c")
        else:
            new_val = self.editor_entry.get()
        r, c = self.active_cell
        old_val = self.engine.get_raw(r, c)

        if new_val != old_val:
            self._save_undo_state({"type": "set_cell", "r": r, "c": c, "old": old_val, "new": new_val})
            self.engine.set_cell(r, c, new_val)
            self.engine.recalculate_all()
            if self.on_modified_cb:
                self.on_modified_cb()

        self._cleanup_editor()
        if move_down:
            self._advance_in_selection_or_grid(1, 0)
        elif move_right:
            self._advance_in_selection_or_grid(0, 1)
        elif move_up:
            self._advance_in_selection_or_grid(-1, 0)
        elif move_left:
            self._advance_in_selection_or_grid(0, -1)
        else:
            self.redraw()

    def cancel_inline_edit(self):
        """Cancel inline edit without saving."""
        if not self.is_editing:
            return
        self._cleanup_editor()
        self.redraw()

    def _cleanup_editor(self):
        self._hide_formula_autocomplete()
        self.delete("formula_ref_hl")
        self.is_editing = False
        if self.editor_entry:
            self.editor_entry.destroy()
            self.editor_entry = None
        self.delete("editor_win")
        self.focus_set()
        self._notify_select()

    def _notify_select(self):
        """Notify parent tab of active cell change."""
        if self.on_cell_select_cb:
            r, c = self.active_cell
            raw_text = self.engine.get_raw(r, c)
            self.on_cell_select_cb((r, c), raw_text, in_editor=False)

    # -------------------------------------------------------------------------
    # Undo / Redo Mechanics
    # -------------------------------------------------------------------------

    def _save_undo_state(self, action: Dict[str, Any]):
        self._undo_stack.append(action)
        self._redo_stack.clear()

    def undo(self):
        if not self._undo_stack:
            return
        action = self._undo_stack.pop()
        self._redo_stack.append(action)
        if action["type"] == "set_cell":
            self.engine.set_cell(action["r"], action["c"], action["old"])
        elif action["type"] == "batch_cells":
            for (r, c), old_val in action["old_cells"].items():
                self.engine.set_cell(r, c, old_val)
        elif action["type"] == "styles":
            self.engine.cell_styles = {k: dict(v) for k, v in action["old_styles"].items()}
        elif action["type"] == "replace_sheet":
            self.engine.raw_cells = dict(action["old_raw"])
            self.engine.cell_styles = {k: dict(v) for k, v in action["old_styles"].items()}
        self.engine.recalculate_all()
        self.recompute_bounds()
        self.redraw()
        self._notify_select()
        if self.on_modified_cb:
            self.on_modified_cb()

    def redo(self):
        if not self._redo_stack:
            return
        action = self._redo_stack.pop()
        self._undo_stack.append(action)
        if action["type"] == "set_cell":
            self.engine.set_cell(action["r"], action["c"], action["new"])
        elif action["type"] == "batch_cells":
            for (r, c), new_val in action["new_cells"].items():
                self.engine.set_cell(r, c, new_val)
        elif action["type"] == "styles":
            self.engine.cell_styles = {k: dict(v) for k, v in action["new_styles"].items()}
        elif action["type"] == "replace_sheet":
            self.engine.raw_cells = dict(action["new_raw"])
            self.engine.cell_styles = {k: dict(v) for k, v in action["new_styles"].items()}
        self.engine.recalculate_all()
        self.recompute_bounds()
        self.redraw()
        self._notify_select()
        if self.on_modified_cb:
            self.on_modified_cb()

    # -------------------------------------------------------------------------
    # Selection, Clipboard & Batch Operations
    # -------------------------------------------------------------------------

    def get_selected_range(self) -> Tuple[Tuple[int, int], Tuple[int, int]]:
        min_r = min(self.sel_start[0], self.sel_end[0])
        max_r = max(self.sel_start[0], self.sel_end[0])
        min_c = min(self.sel_start[1], self.sel_end[1])
        max_c = max(self.sel_start[1], self.sel_end[1])
        return ((min_r, min_c), (max_r, max_c))

    def select_all_cells(self):
        self.sel_start = (0, 0)
        self.sel_end = (self.total_rows - 1, self.total_cols - 1)
        self.active_cell = (0, 0)
        self._notify_select()
        self.redraw()

    def clear_selected_cells(self):
        """Clear raw content from all cells in the selected bounding box."""
        (min_r, min_c), (max_r, max_c) = self.get_selected_range()
        old_cells = {}
        new_cells = {}
        for r in range(min_r, max_r + 1):
            for c in range(min_c, max_c + 1):
                if (r, c) in self.engine.raw_cells:
                    old_cells[(r, c)] = self.engine.raw_cells[(r, c)]
                    new_cells[(r, c)] = ""
                    self.engine.set_cell(r, c, "")
        if old_cells:
            self._save_undo_state({"type": "batch_cells", "old_cells": old_cells, "new_cells": new_cells})
            self.engine.recalculate_all()
            self.redraw()
            self._notify_select()
            if self.on_modified_cb:
                self.on_modified_cb()

    def copy_selection(self) -> str:
        """Copy selected range to system clipboard formatted as standard TSV."""
        (min_r, min_c), (max_r, max_c) = self.get_selected_range()
        rows_data = []
        for r in range(min_r, max_r + 1):
            row_vals = []
            for c in range(min_c, max_c + 1):
                # Prefer raw formula if present, else computed value
                val = self.engine.get_raw(r, c)
                row_vals.append(val)
            rows_data.append("\t".join(row_vals))
        tsv_text = "\n".join(rows_data)
        self._copied_source_origin = (min_r, min_c)
        self._copied_tsv = tsv_text
        self.clipboard_clear()
        self.clipboard_append(tsv_text)
        return tsv_text

    def cut_selection(self) -> str:
        tsv = self.copy_selection()
        self.clear_selected_cells()
        return tsv

    def paste_clipboard(self):
        """Paste TSV, Markdown pipe table, CSV, or single-cell text/formulas starting at active cell."""
        try:
            raw_text = self.clipboard_get()
        except tk.TclError:
            return

        cleaned = raw_text.rstrip("\r\n")
        if cleaned == "":
            return

        lines = cleaned.splitlines()
        if not lines:
            return

        # Determine unambiguous structure without splitting single-cell text on spaces/commas
        if "\t" in cleaned:
            parsed_rows = [l.split("\t") for l in lines]
        elif lines[0].strip().startswith("|") and all("|" in l for l in lines if l.strip()):
            parsed_rows = []
            for l in lines:
                stripped_l = l.strip()
                if not stripped_l:
                    continue
                parts = [p.strip() for p in stripped_l.split("|")[1:-1]]
                if parts and not all(re.match(r"^:?-+:?$", p) for p in parts):
                    parsed_rows.append(parts)
        elif (
            len(lines) >= 2
            and not any(l.lstrip().startswith("=") for l in lines if l.strip())
            and all("," in l for l in lines if l.strip())
        ):
            parsed_rows = list(csv.reader(io.StringIO(cleaned)))
        else:
            parsed_rows = [[l] for l in lines]

        if not parsed_rows:
            return

        start_r, start_c = self.active_cell
        is_internal_copy = (
            getattr(self, "_copied_tsv", None) is not None
            and getattr(self, "_copied_source_origin", None) is not None
            and cleaned == (self._copied_tsv or "").rstrip("\r\n")
        )
        dr_shift = (start_r - self._copied_source_origin[0]) if is_internal_copy else 0
        dc_shift = (start_c - self._copied_source_origin[1]) if is_internal_copy else 0

        old_cells = {}
        new_cells = {}

        for dr, row_data in enumerate(parsed_rows):
            r = start_r + dr
            for dc, cell_text in enumerate(row_data):
                c = start_c + dc
                if is_internal_copy and (dr_shift != 0 or dc_shift != 0) and isinstance(cell_text, str) and cell_text.startswith("="):
                    cell_text = shift_formula_references(cell_text, dr_shift, dc_shift)
                old_cells[(r, c)] = self.engine.get_raw(r, c)
                new_cells[(r, c)] = cell_text
                self.engine.set_cell(r, c, cell_text)

        self._save_undo_state({"type": "batch_cells", "old_cells": old_cells, "new_cells": new_cells})
        self.engine.recalculate_all()
        self.recompute_bounds()
        max_cols = max((len(row) for row in parsed_rows), default=1)
        self.sel_start = (start_r, start_c)
        self.sel_end = (start_r + len(parsed_rows) - 1, start_c + max(1, max_cols) - 1)
        self.redraw()
        self._notify_select()
        if self.on_modified_cb:
            self.on_modified_cb()


class FormulaBarText(_TK_TEXT_BASE):
    """Word-wrapped multi-line formula/cell preview editor synced with a StringVar."""

    def __init__(self, parent, textvariable: Optional["tk.StringVar"] = None,
                 height_change_cb: Optional[Callable[[], None]] = None, **kwargs):
        kwargs.setdefault("wrap", tk.WORD)
        kwargs.setdefault("height", 1)
        kwargs.setdefault("undo", True)
        super().__init__(parent, **kwargs)
        self._textvariable = textvariable
        self._height_change_cb = height_change_cb
        self._syncing_var = False
        if self._textvariable is not None:
            self._sync_from_var()
            self._textvariable.trace_add("write", self._on_var_write)

    def _on_var_write(self, *_args):
        if self._syncing_var:
            return
        self._sync_from_var()

    def _sync_from_var(self):
        if self._textvariable is None:
            return
        new_val = self._textvariable.get()
        cur_val = super().get("1.0", "end-1c")
        self._syncing_var = True
        try:
            if cur_val != new_val:
                super().delete("1.0", tk.END)
                if new_val:
                    super().insert("1.0", new_val)
            if self._height_change_cb:
                self._height_change_cb()
        finally:
            self._syncing_var = False

    def sync_to_var(self):
        if self._textvariable is None or self._syncing_var:
            return
        cur_val = super().get("1.0", "end-1c")
        self._syncing_var = True
        try:
            if self._textvariable.get() != cur_val:
                self._textvariable.set(cur_val)
        finally:
            self._syncing_var = False

    def get(self, index1=None, index2=None) -> str:
        if index1 is None and index2 is None:
            return super().get("1.0", "end-1c")
        if index1 == 0:
            index1 = "1.0"
        return super().get(index1, index2)

    def delete(self, index1, index2=None):
        if index1 == 0:
            index1 = "1.0"
        res = super().delete(index1, index2)
        self.sync_to_var()
        if self._height_change_cb:
            self._height_change_cb()
        return res

    def insert(self, index, chars, *args):
        if index == 0:
            index = "1.0"
        res = super().insert(index, chars, *args)
        self.sync_to_var()
        if self._height_change_cb:
            self._height_change_cb()
        return res


# =============================================================================
# SpreadsheetTab Container (Notebook Page)
# =============================================================================

class SpreadsheetTab(_TK_FRAME_BASE):
    """Complete Excel-like spreadsheet tab with formula bar, grid, and AI bridge."""

    def __init__(self, parent, theme: Optional[Dict] = None, on_modified_callback: Optional[Callable] = None,
                 on_selection_change: Optional[Callable] = None):
        super().__init__(parent)
        self.parent = parent
        self.theme = theme or {}
        self.on_modified_callback = on_modified_callback
        self.on_selection_change = on_selection_change

        # Polymorphic properties matching DocumentTab
        self.tab_type = "spreadsheet"
        self.file_path: Optional[str] = None
        self.is_modified = False
        self.current_mode = "spreadsheet"
        self.snapshots: List[Dict[str, Any]] = []

        # Engines
        self.engine = FormulaEngine()
        self.default_wrap: bool = False
        self.formula_bar_expanded: bool = False
        self._formula_bar_height: int = 1
        self._last_fill_color: str = "#fef08a"
        self._last_font_color: str = "#dc2626"

        self._setup_ui()

    def _setup_ui(self):
        """Construct the quick functions ribbon, expandable wrapped formula bar, and 2D grid."""
        # Top Quick Functions & Formatting Ribbon Bar
        self.toolbar_frame = ttk.Frame(self, padding=(4, 4, 4, 2))
        self.toolbar_frame.pack(fill=tk.X, side=tk.TOP)

        # Quick Math, Formatting & Action Buttons
        btn_frame = ttk.Frame(self.toolbar_frame)
        btn_frame.pack(side=tk.LEFT)

        b_sum = ttk.Button(btn_frame, text="∑ Sum", command=self._insert_sum_formula, style="Toolbar.TButton")
        b_sum.pack(side=tk.LEFT, padx=1)
        ToolTip(b_sum, "Auto-insert SUM formula for column or selected range")

        b_avg = ttk.Button(btn_frame, text="x̄ Avg", command=self._insert_avg_formula, style="Toolbar.TButton")
        b_avg.pack(side=tk.LEFT, padx=1)
        ToolTip(b_avg, "Auto-insert AVERAGE formula")

        b_rnd = ttk.Button(btn_frame, text="Round", command=self._insert_round_formula, style="Toolbar.TButton")
        b_rnd.pack(side=tk.LEFT, padx=1)
        ToolTip(b_rnd, "Round active cell formula or value to 2 decimal places")

        self.b_wrap = ttk.Button(btn_frame, text="↵ Wrap", command=self.toggle_wrap_selection, style="Toolbar.TButton")
        self.b_wrap.pack(side=tk.LEFT, padx=1)
        ToolTip(self.b_wrap, "Toggle word wrap on selected cells or entire sheet (Ctrl+Shift+W)")

        self.b_freeze = ttk.Button(btn_frame, text="❄ Freeze", command=self.toggle_freeze_top_row, style="Toolbar.TButton")
        self.b_freeze.pack(side=tk.LEFT, padx=1)
        ToolTip(self.b_freeze, "Freeze/pin top Row 1 headers while scrolling")

        b_sort_az = ttk.Button(btn_frame, text="A→Z", command=lambda: self.sort_active_column(True), width=4, style="Toolbar.TButton")
        b_sort_az.pack(side=tk.LEFT, padx=1)
        ToolTip(b_sort_az, "Sort table rows ascending (A→Z / 0→9) by the active column")

        b_sort_za = ttk.Button(btn_frame, text="Z→A", command=lambda: self.sort_active_column(False), width=4, style="Toolbar.TButton")
        b_sort_za.pack(side=tk.LEFT, padx=1)
        ToolTip(b_sort_za, "Sort table rows descending (Z→A / 9→0) by the active column")

        b_bold = ttk.Button(btn_frame, text="𝐁", command=self.toggle_bold_selection, width=3, style="Toolbar.TButton")
        b_bold.pack(side=tk.LEFT, padx=1)
        ToolTip(b_bold, "Toggle Bold font on selected cells (Ctrl+B)")

        b_italic = ttk.Button(btn_frame, text="𝐼", command=self.toggle_italic_selection, width=3, style="Toolbar.TButton")
        b_italic.pack(side=tk.LEFT, padx=1)
        ToolTip(b_italic, "Toggle Italic font on selected cells (Ctrl+I)")

        b_underline = ttk.Button(btn_frame, text="U̲", command=self.toggle_underline_selection, width=3, style="Toolbar.TButton")
        b_underline.pack(side=tk.LEFT, padx=1)
        ToolTip(b_underline, "Toggle Underline font on selected cells (Ctrl+U)")

        # Fill Color split button (applies active fill or opens palette)
        self._fill_group = ttk.Frame(btn_frame)
        self._fill_group.pack(side=tk.LEFT, padx=1)
        fill_left = ttk.Frame(self._fill_group)
        fill_left.pack(side=tk.LEFT)
        self.b_fill_apply = ttk.Button(
            fill_left, text="🎨", width=3,
            command=lambda: self.set_cell_bg_color(self._last_fill_color),
            style="Toolbar.TButton",
        )
        self.b_fill_apply.pack(side=tk.TOP)
        self._fill_swatch = tk.Frame(fill_left, height=3, bg=self._last_fill_color)
        self._fill_swatch.pack(side=tk.TOP, fill=tk.X)
        b_fill_drop = ttk.Button(
            self._fill_group, text="▾", width=2,
            command=self._open_fill_palette,
            style="Toolbar.TButton",
        )
        b_fill_drop.pack(side=tk.LEFT, fill=tk.Y)
        ToolTip(self.b_fill_apply, "Apply active cell fill/highlight color to selection")
        ToolTip(b_fill_drop, "Choose cell fill/highlight color, custom color, or No Fill")

        # Font Color split button (applies active font color or opens palette)
        self._font_group = ttk.Frame(btn_frame)
        self._font_group.pack(side=tk.LEFT, padx=1)
        font_left = ttk.Frame(self._font_group)
        font_left.pack(side=tk.LEFT)
        self.b_font_apply = ttk.Button(
            font_left, text="A", width=3,
            command=lambda: self.set_cell_fg_color(self._last_font_color),
            style="Toolbar.TButton",
        )
        self.b_font_apply.pack(side=tk.TOP)
        self._font_swatch = tk.Frame(font_left, height=3, bg=self._last_font_color)
        self._font_swatch.pack(side=tk.TOP, fill=tk.X)
        b_font_drop = ttk.Button(
            self._font_group, text="▾", width=2,
            command=self._open_font_palette,
            style="Toolbar.TButton",
        )
        b_font_drop.pack(side=tk.LEFT, fill=tk.Y)
        ToolTip(self.b_font_apply, "Apply active font color to selected cells")
        ToolTip(b_font_drop, "Choose font color, custom color, or Automatic (Default)")

        # Cell Alignment menu button
        self.b_align = ttk.Menubutton(btn_frame, text="≡▾", style="Toolbar.TButton")
        align_tb_menu = tk.Menu(self.b_align, tearoff=0)
        align_tb_menu.add_command(label="Left", command=lambda: self.set_alignment("left"))
        align_tb_menu.add_command(label="Center", command=lambda: self.set_alignment("center"))
        align_tb_menu.add_command(label="Right", command=lambda: self.set_alignment("right"))
        align_tb_menu.add_separator()
        align_tb_menu.add_command(label="Auto (Default)", command=lambda: self.set_alignment(""))
        self.b_align.config(menu=align_tb_menu)
        self.b_align.pack(side=tk.LEFT, padx=1)
        ToolTip(self.b_align, "Align text horizontally inside selected cells (Left, Center, Right, or Auto)")

        b_clear_fmt = ttk.Button(btn_frame, text="🧹", command=self.clear_formatting_selection, width=3, style="Toolbar.TButton")
        b_clear_fmt.pack(side=tk.LEFT, padx=1)
        ToolTip(b_clear_fmt, "Clear visual formatting (fill, font color, bold/italic/underline, alignment, number format) from selected cells")

        b_curr = ttk.Button(btn_frame, text="$", command=lambda: self.format_selection("currency"), width=3, style="Toolbar.TButton")
        b_curr.pack(side=tk.LEFT, padx=1)
        ToolTip(b_curr, "Format selection as Currency ($X.XX)")

        b_pct = ttk.Button(btn_frame, text="%", command=lambda: self.format_selection("percent"), width=3, style="Toolbar.TButton")
        b_pct.pack(side=tk.LEFT, padx=1)
        ToolTip(b_pct, "Format selection as Percentage (XX.X%)")

        b_dec = ttk.Button(btn_frame, text=".00", command=lambda: self.format_selection("fixed2"), width=4, style="Toolbar.TButton")
        b_dec.pack(side=tk.LEFT, padx=1)
        ToolTip(b_dec, "Format selection with 2 decimal places")

        b_row = ttk.Button(btn_frame, text="+ Row", command=self._insert_row_above, style="Toolbar.TButton")
        b_row.pack(side=tk.LEFT, padx=1)
        ToolTip(b_row, "Insert empty row above active cell")

        b_col = ttk.Button(btn_frame, text="+ Col", command=self._insert_col_left, style="Toolbar.TButton")
        b_col.pack(side=tk.LEFT, padx=1)
        ToolTip(b_col, "Insert empty column to the left of active cell")

        b_md = ttk.Button(btn_frame, text="📋 MD Table", command=self._copy_as_markdown_table, style="Toolbar.TButton")
        b_md.pack(side=tk.LEFT, padx=1)
        ToolTip(b_md, "Copy sheet or selected range as a GitHub-flavored Markdown table")

        # Live Formula Result Preview Badge
        self.formula_preview_var = tk.StringVar(value="")
        self.formula_preview_lbl = ttk.Label(
            self.toolbar_frame, textvariable=self.formula_preview_var,
            font=("Segoe UI", 9, "italic bold"), foreground="#7c3aed"
        )
        self.formula_preview_lbl.pack(side=tk.RIGHT, padx=(6, 4))

        # Second Tier: Expandable, Word-Wrapped Cell Preview & Formula Bar
        self.formula_bar_frame = ttk.Frame(self, padding=(4, 2, 4, 4))
        self.formula_bar_frame.pack(fill=tk.X, side=tk.TOP)

        # Coordinate box (e.g. "A1")
        self.coord_var = tk.StringVar(value="A1")
        self.coord_entry = ttk.Entry(
            self.formula_bar_frame, textvariable=self.coord_var,
            width=8, font=("Segoe UI", 9, "bold"), justify="center"
        )
        self.coord_entry.pack(side=tk.LEFT, anchor="n", padx=(2, 6), pady=1)
        self.coord_entry.bind("<Return>", self._on_coord_entry_submit)
        ToolTip(self.coord_entry, "Active cell or range coordinate (type to jump, e.g. B4 or A1:C10)")

        # fx Label
        fx_label = ttk.Label(self.formula_bar_frame, text="fx", font=("Segoe UI", 10, "italic bold"), foreground="#5b21b6")
        fx_label.pack(side=tk.LEFT, anchor="n", padx=(2, 4), pady=2)
        ToolTip(fx_label, "Cell Preview & Formula Bar (auto-wraps text; Return commits, Shift/Alt+Return inserts newline)")

        # Expand / Collapse toggle button (right side of formula bar)
        self.formula_expand_btn = ttk.Button(
            self.formula_bar_frame, text="▾", width=3,
            command=self._toggle_formula_bar_expand, style="Toolbar.TButton"
        )
        self.formula_expand_btn.pack(side=tk.RIGHT, anchor="n", padx=(4, 2))
        ToolTip(self.formula_expand_btn, "Expand or collapse wrapped cell preview window")

        # Wrapped multi-line formula / cell preview input
        self.formula_var = tk.StringVar()
        self._formula_holder = ttk.Frame(self.formula_bar_frame)
        self._formula_holder.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(2, 2))

        self.formula_vscroll = ttk.Scrollbar(self._formula_holder, orient=tk.VERTICAL)
        self.formula_entry = FormulaBarText(
            self._formula_holder,
            textvariable=self.formula_var,
            height_change_cb=self._update_formula_bar_height,
            font=("Segoe UI", 9),
            wrap=tk.WORD,
            height=1,
            undo=True,
            relief=tk.SOLID,
            borderwidth=1,
            highlightthickness=1,
            highlightbackground="#cbd5e1",
            highlightcolor="#7c3aed",
            padx=6,
            pady=3,
            yscrollcommand=self.formula_vscroll.set,
        )
        self.formula_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.formula_vscroll.config(command=self.formula_entry.yview)

        self.formula_entry.bind("<Return>", self._on_formula_bar_submit)
        self.formula_entry.bind("<Shift-Return>", self._on_formula_bar_newline)
        self.formula_entry.bind("<Alt-Return>", self._on_formula_bar_newline)
        self.formula_entry.bind("<Escape>", self._on_formula_bar_escape)
        self.formula_entry.bind("<KeyRelease>", self._on_formula_bar_key_release)
        self.formula_entry.bind("<<Paste>>", self._schedule_formula_bar_sync, add="+")
        self.formula_entry.bind("<<Cut>>", self._schedule_formula_bar_sync, add="+")
        self.formula_entry.bind("<Configure>", lambda e: self._update_formula_bar_height())
        self.formula_entry.bind("<Button-3>", self._show_formula_bar_context_menu)
        self._apply_formula_bar_theme()

        # Central 2D Grid with Scrollbars
        grid_container = ttk.Frame(self)
        grid_container.pack(fill=tk.BOTH, expand=True)

        self.v_scroll = ttk.Scrollbar(grid_container, orient=tk.VERTICAL)
        self.v_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        self.h_scroll = ttk.Scrollbar(grid_container, orient=tk.HORIZONTAL)
        self.h_scroll.pack(side=tk.BOTTOM, fill=tk.X)

        self.grid_widget = SpreadsheetGrid(
            grid_container, self.engine,
            on_cell_select=self._on_cell_selected,
            on_modified=self._on_grid_modified,
            theme=self.theme
        )
        self.grid_widget.tab = self
        self.grid_widget.pack(fill=tk.BOTH, expand=True)

        self.grid_widget.config(
            xscrollcommand=self._on_grid_xscroll,
            yscrollcommand=self._on_grid_yscroll
        )
        self.h_scroll.config(command=self.grid_widget.xview)
        self.v_scroll.config(command=self.grid_widget.yview)

        # Bind Context Menu
        self.grid_widget.bind("<Button-3>", self._show_context_menu)

    # -------------------------------------------------------------------------
    # Scroll Synchronization Handlers
    # -------------------------------------------------------------------------

    def _on_grid_xscroll(self, *args):
        """Synchronize horizontal scrollbar thumb and refresh canvas if viewport moved."""
        self.h_scroll.set(*args)
        if hasattr(self, "grid_widget"):
            self.grid_widget._check_and_redraw_if_moved()

    def _on_grid_yscroll(self, *args):
        """Synchronize vertical scrollbar thumb and refresh canvas if viewport moved."""
        self.v_scroll.set(*args)
        if hasattr(self, "grid_widget"):
            self.grid_widget._check_and_redraw_if_moved()

    # -------------------------------------------------------------------------
    # Formula Bar & UI Synchronization
    # -------------------------------------------------------------------------

    def _apply_formula_bar_theme(self):
        """Apply active light/dark theme colors to the formula/preview text box."""
        if not hasattr(self, "formula_entry"):
            return
        t = self.theme or {}
        bg = t.get("visual_bg") or t.get("editor_bg") or "#ffffff"
        fg = t.get("visual_fg") or t.get("editor_fg") or "#1e293b"
        accent = t.get("accent_purple") or "#7c3aed"
        sel_bg = "#3b1d6e" if bg.lower().startswith("#1") or bg.lower().startswith("#2") or bg.lower().startswith("#0") else "#ede9fe"
        try:
            self.formula_entry.configure(
                bg=bg,
                fg=fg,
                insertbackground=fg,
                selectbackground=sel_bg,
                selectforeground=fg,
                highlightcolor=accent,
            )
        except tk.TclError:
            pass

    def _toggle_formula_bar_expand(self):
        """Toggle between compact auto-sizing mode (1-3 lines) and expanded 6-line preview."""
        self.formula_bar_expanded = not getattr(self, "formula_bar_expanded", False)
        if hasattr(self, "formula_expand_btn"):
            self.formula_expand_btn.configure(text="▴" if self.formula_bar_expanded else "▾")
        self._update_formula_bar_height()

    def _update_formula_bar_height(self):
        """Resize wrapped formula/preview bar height and toggle scrollbar visibility."""
        if not hasattr(self, "formula_entry"):
            return
        txt = self.formula_entry.get()
        if getattr(self, "formula_bar_expanded", False):
            target_h = 6
            need_scroll = True
        else:
            chars_per_line = 90
            try:
                w_px = self.formula_entry.winfo_width()
                if w_px > 60:
                    chars_per_line = max(35, (w_px - 16) // 7)
            except Exception:
                pass
            est_lines = 0
            for para in (txt or "").split("\n"):
                est_lines += max(1, (len(para) + chars_per_line - 1) // chars_per_line) if para else 1
            est_lines = max(1, est_lines)
            try:
                if self.formula_entry.winfo_width() > 60:
                    disp = self.formula_entry.count("1.0", "end-1c", "displaylines")
                    if disp and int(disp[0]) > 0:
                        est_lines = max(1, int(disp[0]))
            except Exception:
                pass
            target_h = min(3, est_lines)
            need_scroll = est_lines > 3

        if target_h != getattr(self, "_formula_bar_height", 1):
            self._formula_bar_height = target_h
            self.formula_entry.configure(height=target_h)

        if hasattr(self, "formula_vscroll"):
            if need_scroll:
                if not self.formula_vscroll.winfo_ismapped():
                    self.formula_vscroll.pack(side=tk.RIGHT, fill=tk.Y)
            else:
                if self.formula_vscroll.winfo_ismapped():
                    self.formula_vscroll.pack_forget()

    def _schedule_formula_bar_sync(self, _event=None):
        """Sync formula bar after menu-driven <<Paste>>/<<Cut>> virtual events complete."""
        def _do_sync():
            if hasattr(self, "formula_entry") and self.formula_entry.winfo_exists():
                self.formula_entry.sync_to_var()
                self._update_formula_bar_height()
                self._on_formula_bar_typing(None)
        self.after_idle(_do_sync)

    def _on_formula_bar_key_release(self, event):
        self.formula_entry.sync_to_var()
        self._update_formula_bar_height()
        self._on_formula_bar_typing(event)

    def _on_formula_bar_newline(self, event):
        """Insert a literal newline in the wrapped cell preview / formula editor."""
        self.formula_entry.insert(tk.INSERT, "\n")
        self._update_formula_bar_height()
        self._on_formula_bar_typing(event)
        return "break"

    def _on_formula_bar_escape(self, event):
        """Revert pending formula bar edits and return focus to grid."""
        self.grid_widget.delete("formula_ref_hl")
        r, c = self.grid_widget.active_cell
        self.formula_var.set(self.engine.get_raw(r, c))
        self._update_formula_bar_height()
        self.grid_widget.focus_set()
        return "break"

    def _show_formula_bar_context_menu(self, event):
        """Right-click Cut / Copy / Paste / Select All / Expand menu for formula preview bar."""
        w = self.formula_entry
        has_sel = bool(w.tag_ranges(tk.SEL))
        has_clip = False
        try:
            has_clip = bool(self.clipboard_get())
        except tk.TclError:
            has_clip = False

        def _cut():
            if w.tag_ranges(tk.SEL):
                sel = w.get(tk.SEL_FIRST, tk.SEL_LAST)
                self.clipboard_clear()
                self.clipboard_append(sel)
                w.delete(tk.SEL_FIRST, tk.SEL_LAST)
                w.sync_to_var()
                self._update_formula_bar_height()
                self._on_formula_bar_typing(None)

        def _copy():
            if w.tag_ranges(tk.SEL):
                sel = w.get(tk.SEL_FIRST, tk.SEL_LAST)
                self.clipboard_clear()
                self.clipboard_append(sel)

        def _paste():
            try:
                clip = self.clipboard_get()
            except tk.TclError:
                return
            if w.tag_ranges(tk.SEL):
                w.delete(tk.SEL_FIRST, tk.SEL_LAST)
            w.insert(tk.INSERT, clip)
            w.sync_to_var()
            self._update_formula_bar_height()
            self._on_formula_bar_typing(None)

        def _select_all():
            w.tag_add(tk.SEL, "1.0", "end-1c")
            w.mark_set(tk.INSERT, "end-1c")

        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Cut", state=tk.NORMAL if has_sel else tk.DISABLED, command=_cut)
        menu.add_command(label="Copy", state=tk.NORMAL if has_sel else tk.DISABLED, command=_copy)
        menu.add_command(label="Paste", state=tk.NORMAL if has_clip else tk.DISABLED, command=_paste)
        menu.add_separator()
        menu.add_command(label="Select All", command=_select_all)
        menu.add_separator()
        exp_lbl = "Collapse Preview Window" if getattr(self, "formula_bar_expanded", False) else "Expand Preview Window"
        menu.add_command(label=exp_lbl, command=self._toggle_formula_bar_expand)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _on_cell_selected(self, coord: Tuple[int, int], raw_text: str, in_editor: bool = False):
        """Update coordinate box and formula bar when user selects or edits a cell."""
        r, c = coord
        ref_name = cell_to_ref(r, c)
        (min_r, min_c), (max_r, max_c) = self.grid_widget.get_selected_range()
        if max_r > min_r or max_c > min_c:
            ref_name = f"{cell_to_ref(min_r, min_c)}:{cell_to_ref(max_r, max_c)}"

        self.coord_var.set(ref_name)
        focused = None
        try:
            focused = self.focus_get()
        except Exception:
            pass
        if (not in_editor or focused is not getattr(self, "formula_entry", None)) and self.formula_var.get() != raw_text:
            self.formula_var.set(raw_text)
        self._update_formula_bar_height()

        if not in_editor:
            if isinstance(raw_text, str) and raw_text.startswith("="):
                val = self.engine.get_value(r, c)
                if val is not None and not (isinstance(val, str) and val in FormulaEngine._ALL_ERRORS) and val != "":
                    self.formula_preview_var.set(f"= {self.grid_widget._format_display_value(val, r, c)}")
                else:
                    self.formula_preview_var.set("")
            else:
                self.formula_preview_var.set("")

        if self.on_selection_change:
            self.on_selection_change()

    def _on_coord_entry_submit(self, event):
        """Jump to coordinate or range typed in coordinate entry."""
        target = self.coord_var.get().strip().upper()
        rng = parse_range_ref(target)
        if rng:
            (r1, c1), (r2, c2) = rng
            self.grid_widget.active_cell = (r1, c1)
            self.grid_widget.sel_start = (r1, c1)
            self.grid_widget.sel_end = (r2, c2)
            self.grid_widget._ensure_cell_visible(r1, c1)
            self.grid_widget.redraw()
            return

        single = parse_cell_ref(target)
        if single:
            r, c = single
            self.grid_widget.active_cell = (r, c)
            self.grid_widget.sel_start = (r, c)
            self.grid_widget.sel_end = (r, c)
            self.grid_widget._ensure_cell_visible(r, c)
            self.grid_widget.redraw()

    def _on_formula_bar_typing(self, event):
        """Sync text from top formula bar directly to inline editor and update live preview."""
        txt = self.formula_var.get()
        if self.grid_widget.is_editing and self.grid_widget.editor_entry:
            if isinstance(self.grid_widget.editor_entry, tk.Text):
                self.grid_widget.editor_entry.delete("1.0", tk.END)
                self.grid_widget.editor_entry.insert("1.0", txt)
            else:
                self.grid_widget.editor_entry.delete(0, tk.END)
                self.grid_widget.editor_entry.insert(0, txt.replace("\n", " "))

        self.grid_widget._draw_formula_ref_highlights(txt)

        # Update live formula preview badge
        if txt.startswith("=") and len(txt) > 2:
            try:
                r, c = self.grid_widget.active_cell
                prev_val = self.engine._eval_formula(txt[1:], r, c)
                if prev_val is not None and not (isinstance(prev_val, str) and prev_val in FormulaEngine._ALL_ERRORS):
                    fmt_val = self.grid_widget._format_display_value(prev_val, r, c)
                    self.formula_preview_var.set(f"= {fmt_val}")
                else:
                    self.formula_preview_var.set("")
            except Exception:
                self.formula_preview_var.set("")
        else:
            self.formula_preview_var.set("")

    def _on_formula_bar_submit(self, event=None):
        """Commit formula bar text to active cell."""
        if hasattr(self, "formula_entry"):
            self.formula_entry.sync_to_var()
        self.grid_widget.delete("formula_ref_hl")
        new_val = self.formula_var.get()
        r, c = self.grid_widget.active_cell
        old_val = self.engine.get_raw(r, c)
        if new_val != old_val:
            self.grid_widget._save_undo_state({"type": "set_cell", "r": r, "c": c, "old": old_val, "new": new_val})
            if "\n" in new_val:
                st = dict(self.engine.cell_styles.get((r, c), {}))
                st["wrap"] = True
                self.engine.cell_styles[(r, c)] = st
            self.engine.set_cell(r, c, new_val)
            self.engine.recalculate_all()
            self.grid_widget.recompute_bounds()
            self._on_grid_modified()
            self.grid_widget.redraw()
        self._update_formula_bar_height()
        self.grid_widget.focus_set()
        return "break"

    def _on_grid_modified(self):
        self.is_modified = True
        if self.on_modified_callback:
            self.on_modified_callback()
        if self.on_selection_change:
            self.on_selection_change()

    # -------------------------------------------------------------------------
    # Quick Function Helpers
    # -------------------------------------------------------------------------

    def _insert_sum_formula(self):
        """Automatically detect column above active cell and insert =SUM(X1:XN)."""
        r, c = self.grid_widget.active_cell
        (min_r, min_c), (max_r, max_c) = self.grid_widget.get_selected_range()
        if max_r > min_r:
            formula = f"=SUM({cell_to_ref(min_r, min_c)}:{cell_to_ref(max_r, min_c)})"
            target_r = max_r + 1
            target_c = min_c
        elif r > 0:
            formula = f"=SUM({cell_to_ref(0, c)}:{cell_to_ref(r - 1, c)})"
            target_r, target_c = r, c
        else:
            formula = "=SUM()"
            target_r, target_c = r, c

        old_val = self.engine.get_raw(target_r, target_c)
        self.grid_widget._save_undo_state({"type": "set_cell", "r": target_r, "c": target_c, "old": old_val, "new": formula})
        self.engine.set_cell(target_r, target_c, formula)
        self.engine.recalculate_all()
        self.grid_widget.active_cell = (target_r, target_c)
        self.grid_widget.sel_start = (target_r, target_c)
        self.grid_widget.sel_end = (target_r, target_c)
        self.formula_var.set(formula)
        self.grid_widget.recompute_bounds()
        self._on_grid_modified()
        self.grid_widget.redraw()

    def _insert_avg_formula(self):
        r, c = self.grid_widget.active_cell
        if r > 0:
            formula = f"=AVERAGE({cell_to_ref(0, c)}:{cell_to_ref(r - 1, c)})"
        else:
            formula = "=AVERAGE()"
        self.formula_var.set(formula)
        self._on_formula_bar_submit(None)

    def _insert_round_formula(self):
        r, c = self.grid_widget.active_cell
        raw = self.engine.get_raw(r, c)
        if raw.startswith("="):
            inner = raw[1:]
            formula = f"=ROUND({inner}, 2)"
        elif raw:
            formula = f"=ROUND({raw}, 2)"
        else:
            formula = "=ROUND(A1, 2)"
        self.formula_var.set(formula)
        self._on_formula_bar_submit(None)

    def _structural_edit(self, axis: str, boundary: int, delta: int) -> None:
        """Insert (delta > 0) or delete (delta < 0) rows/cols at *boundary*, adjusting every formula on the sheet."""
        eng = self.engine
        old_raw = dict(eng.raw_cells)
        old_styles = self.grid_widget._snapshot_styles()
        del_end = boundary + (-delta) - 1 if delta < 0 else None

        def _map(coord):
            r, c = coord
            v = r if axis == "row" else c
            if delta < 0:
                if boundary <= v <= del_end:
                    return None
                nv = v + delta if v > del_end else v
            else:
                nv = v + delta if v >= boundary else v
            return (nv, c) if axis == "row" else (r, nv)

        new_cells = {}
        for coord, val in old_raw.items():
            nc = _map(coord)
            if nc is None:
                continue
            if isinstance(val, str) and val.startswith("="):
                val = _adjust_formula_for_structural_edit(val, axis, boundary, delta)
            new_cells[nc] = val
        new_styles = {}
        for coord, st in old_styles.items():
            nc = _map(coord)
            if nc is not None:
                new_styles[nc] = dict(st)

        self.grid_widget._save_undo_state({
            "type": "replace_sheet",
            "old_raw": old_raw,
            "old_styles": old_styles,
            "new_raw": dict(new_cells),
            "new_styles": {k: dict(v) for k, v in new_styles.items()},
        })
        eng.raw_cells = new_cells
        eng.cell_styles = new_styles
        eng.recalculate_all()
        if delta < 0:
            g = self.grid_widget
            ar, ac = g.active_cell
            g.active_cell = (max(0, boundary), ac) if axis == "row" else (ar, max(0, boundary))
            g.sel_start = g.active_cell
            g.sel_end = g.active_cell
        self.grid_widget.recompute_bounds()
        self._on_grid_modified()
        self.grid_widget.redraw()

    def _insert_row_above(self):
        r, _ = self.grid_widget.active_cell
        self._structural_edit("row", r, 1)

    def _insert_row_below(self):
        r, _ = self.grid_widget.active_cell
        self._structural_edit("row", r + 1, 1)

    def _delete_selected_rows(self):
        (min_r, _), (max_r, _) = self.grid_widget.get_selected_range()
        self._structural_edit("row", min_r, -(max_r - min_r + 1))

    def _insert_col_left(self):
        _, c = self.grid_widget.active_cell
        self._structural_edit("col", c, 1)

    def _insert_col_right(self):
        _, c = self.grid_widget.active_cell
        self._structural_edit("col", c + 1, 1)

    def _delete_selected_cols(self):
        (_, min_c), (_, max_c) = self.grid_widget.get_selected_range()
        self._structural_edit("col", min_c, -(max_c - min_c + 1))

    def toggle_bold_selection(self):
        """Toggle bold formatting on selected cells."""
        self.grid_widget.toggle_bold_selection()

    def toggle_italic_selection(self):
        """Toggle italic formatting on selected cells."""
        self.grid_widget.toggle_italic_selection()

    def toggle_underline_selection(self):
        """Toggle underline formatting on selected cells."""
        self.grid_widget.toggle_underline_selection()

    def set_cell_bg_color(self, color: Optional[str]):
        """Set or clear fill/highlight color on selected cells."""
        self.grid_widget.set_cell_bg_color(color)
        norm = _normalize_hex_color(color) if color is not None else None
        if norm:
            self._last_fill_color = norm
            if hasattr(self, "_fill_swatch"):
                self._fill_swatch.config(bg=norm)
            self._notify_status(f"Cell fill color set to {norm}")
        else:
            self._notify_status("Cell fill color cleared")

    def set_cell_fg_color(self, color: Optional[str]):
        """Set or reset font color on selected cells."""
        self.grid_widget.set_cell_fg_color(color)
        norm = _normalize_hex_color(color) if color is not None else None
        if norm:
            self._last_font_color = norm
            if hasattr(self, "_font_swatch"):
                self._font_swatch.config(bg=norm)
            self._notify_status(f"Cell font color set to {norm}")
        else:
            self._notify_status("Cell font color reset to automatic")

    def clear_formatting_selection(self):
        """Clear all formatting from selected cells."""
        self.grid_widget.clear_formatting_selection()
        self._notify_status("Cleared formatting on selected cells")

    def _open_fill_palette(self):
        _ColorPalettePopup(
            self._fill_group,
            palette=CELL_FILL_PALETTE,
            reset_label="No Fill",
            on_select=self.set_cell_bg_color,
        )

    def _open_font_palette(self):
        _ColorPalettePopup(
            self._font_group,
            palette=CELL_FONT_PALETTE,
            reset_label="Automatic (Default)",
            on_select=self.set_cell_fg_color,
        )

    def _choose_custom_fill_color(self):
        chosen = colorchooser.askcolor(color=self._last_fill_color, title="Choose Fill Color", parent=self)
        if chosen and chosen[1]:
            self.set_cell_bg_color(chosen[1])

    def _choose_custom_font_color(self):
        chosen = colorchooser.askcolor(color=self._last_font_color, title="Choose Font Color", parent=self)
        if chosen and chosen[1]:
            self.set_cell_fg_color(chosen[1])

    def format_selection(self, fmt: str):
        """Format selected cells (currency, percent, fixed2, general)."""
        self.grid_widget.format_selection(fmt)

    def set_alignment(self, align: Optional[str]):
        """Set text alignment on selected cells (left, center, right, or auto/empty)."""
        self.grid_widget.set_alignment(align)

    def _copy_as_markdown_table(self):
        """Format sheet or selection as GitHub Flavored Markdown table and copy."""
        (min_r, min_c), (max_r, max_c) = self.grid_widget.get_selected_range()
        if min_r == max_r and min_c == max_c:
            populated = list(self.engine.raw_cells.keys())
            if populated:
                min_r = min(r for r, c in populated)
                max_r = max(r for r, c in populated)
                min_c = min(c for r, c in populated)
                max_c = max(c for r, c in populated)

        rows = []
        for r in range(min_r, max_r + 1):
            row_items = []
            for c in range(min_c, max_c + 1):
                v = self.engine.get_value(r, c)
                row_items.append(str(v).replace("|", "\\|") if v is not None else "")
            rows.append(row_items)

        if not rows:
            return

        headers = rows[0]
        data_rows = rows[1:] if len(rows) > 1 else []

        md_lines = []
        md_lines.append("| " + " | ".join(headers) + " |")
        md_lines.append("| " + " | ".join(["---"] * len(headers)) + " |")
        for dr in data_rows:
            dr = dr + [""] * (len(headers) - len(dr))
            md_lines.append("| " + " | ".join(dr[:len(headers)]) + " |")

        table_str = "\n".join(md_lines)
        self.clipboard_clear()
        self.clipboard_append(table_str)
        self._notify_status(f"Copied {len(rows)}x{len(headers)} table to clipboard as Markdown")

    def _notify_status(self, message: str):
        """Update status bar or formula preview non-blockingly."""
        notepad = self.winfo_toplevel()
        if hasattr(notepad, "_set_status"):
            notepad._set_status(message)
        elif hasattr(self, "formula_preview_var"):
            self.formula_preview_var.set(message)

    def to_markdown_document(self) -> str:
        """Render spreadsheet as a clean markdown document suitable for PDF/DOCX/HTML export."""
        if getattr(self.grid_widget, "is_editing", False):
            self.grid_widget.commit_inline_edit()
        populated = list(self.engine.raw_cells.keys())
        name = self.get_display_name()
        if not populated:
            return f"# {name}\n\n*Empty Spreadsheet*\n"

        min_r = min(r for r, c in populated)
        max_r = max(r for r, c in populated)
        min_c = min(c for r, c in populated)
        max_c = max(c for r, c in populated)

        lines = [f"# {name}", ""]
        headers = []
        for c in range(min_c, max_c + 1):
            val = self.engine.get_value(min_r, c)
            h_str = str(val).replace("|", "\\|") if val is not None and val != "" else col_index_to_letter(c)
            headers.append(h_str)

        lines.append("| " + " | ".join(headers) + " |")
        lines.append("| " + " | ".join(["---"] * len(headers)) + " |")

        for r in range(min_r + 1, max_r + 1):
            row_items = []
            for c in range(min_c, max_c + 1):
                val = self.engine.get_value(r, c)
                v_str = str(val).replace("|", "\\|") if val is not None and val != "" else ""
                row_items.append(v_str)
            lines.append("| " + " | ".join(row_items) + " |")

        lines.append("")
        return "\n".join(lines)

    def toggle_wrap_selection(self):
        """Toggle word wrap on selected cells."""
        (min_r, min_c), (max_r, max_c) = self.grid_widget.get_selected_range()
        old_styles = self.grid_widget._snapshot_styles()
        first_wrap = self.engine.cell_styles.get((min_r, min_c), {}).get("wrap", self.default_wrap)
        new_wrap = not first_wrap
        for r in range(min_r, max_r + 1):
            for c in range(min_c, max_c + 1):
                st = dict(self.engine.cell_styles.get((r, c), {}))
                st["wrap"] = new_wrap
                self.engine.cell_styles[(r, c)] = st
        self.grid_widget._save_undo_state({"type": "styles", "old_styles": old_styles, "new_styles": self.grid_widget._snapshot_styles()})
        self.grid_widget.recompute_bounds()
        self.grid_widget.redraw()
        self._on_grid_modified()
        if hasattr(self, "b_wrap"):
            self.b_wrap.config(text="↵ Wrap ✓" if new_wrap else "↵ Wrap")
        self._notify_status(f"Word wrap {'enabled' if new_wrap else 'disabled'} on selection")

    def toggle_freeze_top_row(self):
        """Toggle pinned header row 1."""
        self.grid_widget.freeze_top_row = not self.grid_widget.freeze_top_row
        is_frozen = self.grid_widget.freeze_top_row
        if hasattr(self, "b_freeze"):
            self.b_freeze.config(text="❄ Frozen ✓" if is_frozen else "❄ Freeze")
        self.grid_widget.redraw()
        msg = "Row 1 frozen (pinned at top while scrolling)" if is_frozen else "Row 1 unfrozen"
        self._notify_status(msg)

    def sort_active_column(self, ascending: bool = True):
        """Sort rows by active column preserving row integrity, styles, and headers."""
        (min_r, min_c), (max_r, max_c) = self.grid_widget.get_selected_range()
        active_col = self.grid_widget.active_cell[1]

        if max_r > min_r:
            sort_start_r = min_r
            sort_end_r = max_r
            col_span = (min_c, max_c)
        else:
            populated = list(self.engine.raw_cells.keys())
            if not populated:
                return
            sort_start_r = min(r for r, c in populated)
            sort_end_r = max(r for r, c in populated)
            col_span = (min(c for r, c in populated), max(c for r, c in populated))

        if sort_end_r <= sort_start_r:
            return

        has_header = False
        if self.grid_widget.freeze_top_row and sort_start_r == 0:
            has_header = True
        else:
            v0 = self.engine.get_value(sort_start_r, active_col)
            v1 = self.engine.get_value(sort_start_r + 1, active_col)
            st0 = self.engine.cell_styles.get((sort_start_r, active_col), {})
            if st0.get("bold", False):
                has_header = True
            elif isinstance(v0, str) and not isinstance(v1, str):
                has_header = True

        first_data_r = sort_start_r + 1 if has_header else sort_start_r
        if sort_end_r <= first_data_r:
            return

        rows_data = []
        for r in range(first_data_r, sort_end_r + 1):
            val = self.engine.get_value(r, active_col)
            raw_map = {c: self.engine.get_raw(r, c) for c in range(col_span[0], col_span[1] + 1)}
            style_map = {c: dict(self.engine.cell_styles.get((r, c), {})) for c in range(col_span[0], col_span[1] + 1)}
            rows_data.append((r, val, raw_map, style_map))

        def _sort_key(item):
            v = item[1]
            try:
                if isinstance(v, bool):
                    return (1, 0, "true" if v else "false")
                num = float(v)
                return (0, num, "")
            except (ValueError, TypeError):
                return (1, 0, str(v).lower())

        non_blank = [it for it in rows_data if it[1] is not None and it[1] != ""]
        blank_rows = [it for it in rows_data if it[1] is None or it[1] == ""]
        rows_sorted = sorted(non_blank, key=_sort_key, reverse=not ascending) + blank_rows

        old_raw = dict(self.engine.raw_cells)
        old_styles = self.grid_widget._snapshot_styles()
        new_cells = dict(self.engine.raw_cells)
        new_styles = self.grid_widget._snapshot_styles()

        for target_idx, (orig_r, _, raw_map, style_map) in enumerate(rows_sorted):
            target_r = first_data_r + target_idx
            dr = target_r - orig_r
            for c in range(col_span[0], col_span[1] + 1):
                raw_val = raw_map.get(c, "")
                if isinstance(raw_val, str) and raw_val.startswith("=") and dr != 0:
                    shifted_val = shift_formula_references(raw_val, dr, 0)
                else:
                    shifted_val = raw_val
                if shifted_val == "" or shifted_val is None:
                    new_cells.pop((target_r, c), None)
                else:
                    new_cells[(target_r, c)] = shifted_val
                if c in style_map and style_map[c]:
                    new_styles[(target_r, c)] = dict(style_map[c])
                else:
                    new_styles.pop((target_r, c), None)

        self.grid_widget._save_undo_state({
            "type": "replace_sheet",
            "old_raw": old_raw, "old_styles": old_styles,
            "new_raw": dict(new_cells), "new_styles": {k: dict(v) for k, v in new_styles.items()},
        })
        self.engine.raw_cells = new_cells
        self.engine.cell_styles = new_styles
        self.engine.recalculate_all()
        self.grid_widget.redraw()
        self._on_grid_modified()

    def _copy_as_latex_table(self):
        """Format selection as LaTeX tabular code and copy to clipboard."""
        (min_r, min_c), (max_r, max_c) = self.grid_widget.get_selected_range()
        cols_count = max_c - min_c + 1
        alignments = "l" * cols_count
        lines = [r"\begin{tabular}{" + alignments + "}", r"\hline"]
        for r in range(min_r, max_r + 1):
            row_items = []
            for c in range(min_c, max_c + 1):
                val = self.engine.get_value(r, c)
                s = str(val) if val is not None else ""
                s = s.replace("&", r"\&").replace("%", r"\%").replace("_", r"\_").replace("$", r"\$")
                row_items.append(s)
            lines.append(" & ".join(row_items) + r" \\")
            if r == min_r:
                lines.append(r"\hline")
        lines.append(r"\hline")
        lines.append(r"\end{tabular}")
        latex_str = "\n".join(lines)
        self.clipboard_clear()
        self.clipboard_append(latex_str)
        self._notify_status(f"Copied {max_r - min_r + 1}x{cols_count} table to clipboard as LaTeX tabular")

    def _copy_as_csv(self):
        """Format selection as CSV and copy to clipboard."""
        (min_r, min_c), (max_r, max_c) = self.grid_widget.get_selected_range()
        out = io.StringIO()
        writer = csv.writer(out)
        for r in range(min_r, max_r + 1):
            row_vals = [self.engine.get_raw(r, c) for c in range(min_c, max_c + 1)]
            writer.writerow(row_vals)
        csv_str = out.getvalue()
        self.clipboard_clear()
        self.clipboard_append(csv_str)
        self._notify_status("Copied selection to clipboard as CSV")

    # -------------------------------------------------------------------------
    # Context Menu & AI Integration
    # -------------------------------------------------------------------------

    def _show_context_menu(self, event):
        """Open right-click context menu on grid with selection & AI actions."""
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Cut", command=self.grid_widget.cut_selection, accelerator="Ctrl+X")
        menu.add_command(label="Copy", command=self.grid_widget.copy_selection, accelerator="Ctrl+C")
        menu.add_command(label="Paste", command=self.grid_widget.paste_clipboard, accelerator="Ctrl+V")
        menu.add_command(label="Clear", command=self.grid_widget.clear_selected_cells, accelerator="Delete")
        menu.add_command(label="Fill Down", command=self.grid_widget.fill_down_selection, accelerator="Ctrl+D")
        menu.add_command(label="Fill Right", command=self.grid_widget.fill_right_selection, accelerator="Ctrl+R")
        menu.add_separator()
        menu.add_command(label="Sort A→Z (Ascending)", command=lambda: self.sort_active_column(True))
        menu.add_command(label="Sort Z→A (Descending)", command=lambda: self.sort_active_column(False))
        menu.add_separator()
        menu.add_command(label="↵ Toggle Word Wrap", command=self.toggle_wrap_selection, accelerator="Ctrl+Shift+W")
        menu.add_command(label="❄ Toggle Freeze Row 1", command=self.toggle_freeze_top_row)
        menu.add_separator()
        menu.add_command(label="Auto-Fit Column Width(s)", command=self.grid_widget.autofit_all_columns)
        menu.add_command(label="Auto-Fit Row Height(s)", command=self.grid_widget.autofit_all_rows)
        menu.add_separator()
        menu.add_command(label="Insert Row Above", command=self._insert_row_above)
        menu.add_command(label="Insert Row Below", command=self._insert_row_below)
        menu.add_command(label="Delete Selected Row(s)", command=self._delete_selected_rows)
        menu.add_separator()
        menu.add_command(label="Insert Column Left", command=self._insert_col_left)
        menu.add_command(label="Insert Column Right", command=self._insert_col_right)
        menu.add_command(label="Delete Selected Column(s)", command=self._delete_selected_cols)
        menu.add_separator()
        menu.add_command(label="Toggle Bold", command=self.toggle_bold_selection, accelerator="Ctrl+B")
        menu.add_command(label="Toggle Italic", command=self.toggle_italic_selection, accelerator="Ctrl+I")
        menu.add_command(label="Toggle Underline", command=self.toggle_underline_selection, accelerator="Ctrl+U")

        fill_sub = tk.Menu(menu, tearoff=0)
        for lbl, col in (
            ("Yellow Highlight", "#fef08a"),
            ("Soft Green", "#bbf7d0"),
            ("Soft Blue", "#bfdbfe"),
            ("Rose Pink", "#fecdd3"),
            ("Warm Peach", "#fed7aa"),
            ("Light Gray", "#e2e8f0"),
        ):
            fill_sub.add_command(label=lbl, command=lambda hx=col: self.set_cell_bg_color(hx))
        fill_sub.add_separator()
        fill_sub.add_command(label="No Fill", command=lambda: self.set_cell_bg_color(None))
        fill_sub.add_command(label="Custom Color...", command=self._choose_custom_fill_color)
        menu.add_cascade(label="Fill / Highlight Color", menu=fill_sub)

        font_sub = tk.Menu(menu, tearoff=0)
        for lbl, col in (
            ("Red", "#dc2626"),
            ("Blue", "#2563eb"),
            ("Green", "#16a34a"),
            ("Purple", "#7c3aed"),
            ("Orange", "#ea580c"),
            ("Slate", "#334155"),
        ):
            font_sub.add_command(label=lbl, command=lambda hx=col: self.set_cell_fg_color(hx))
        font_sub.add_separator()
        font_sub.add_command(label="Automatic (Default)", command=lambda: self.set_cell_fg_color(None))
        font_sub.add_command(label="Custom Color...", command=self._choose_custom_font_color)
        menu.add_cascade(label="Font Color", menu=font_sub)

        align_sub = tk.Menu(menu, tearoff=0)
        align_sub.add_command(label="Left", command=lambda: self.set_alignment("left"))
        align_sub.add_command(label="Center", command=lambda: self.set_alignment("center"))
        align_sub.add_command(label="Right", command=lambda: self.set_alignment("right"))
        align_sub.add_separator()
        align_sub.add_command(label="Auto (Default)", command=lambda: self.set_alignment(""))
        menu.add_cascade(label="Cell Alignment", menu=align_sub)

        menu.add_command(label="Clear Formatting", command=self.clear_formatting_selection)
        menu.add_command(label="Format as Currency ($)", command=lambda: self.format_selection("currency"))
        menu.add_command(label="Format as Percent (%)", command=lambda: self.format_selection("percent"))
        menu.add_command(label="Format as Decimal (.00)", command=lambda: self.format_selection("fixed2"))
        menu.add_separator()
        menu.add_command(label="💬 Transfer Selection to AI Chat", command=self._transfer_selection_to_chat)
        menu.add_command(label="🤖 Ask AI About Selection", command=self._ask_ai_about_selection)
        menu.add_separator()
        menu.add_command(label="📋 Copy as Markdown Table", command=self._copy_as_markdown_table)
        menu.add_command(label="📄 Copy as LaTeX Tabular", command=self._copy_as_latex_table)
        menu.add_command(label="📊 Copy as CSV", command=self._copy_as_csv)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    @staticmethod
    def _sanitize_cell_for_markdown(val: Any) -> str:
        """Sanitize cell value for robust Markdown table rendering and AI context serialization."""
        if val is None or val == "":
            return ""
        s = str(val)
        # Strip null bytes and non-printable control characters (\x00-\x08, \x0b, \x0c, \x0e-\x1f)
        s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", s)
        # Normalize newlines, carriage returns, and tabs to single spaces
        s = s.replace("\r\n", " ").replace("\r", " ").replace("\n", " ").replace("\t", " ")
        # Neutralize triple backticks so embedded code doesn't terminate markdown blocks prematurely
        s = s.replace("```", "` ` `")
        # Escape literal pipes
        s = s.replace("|", "\\|")
        # Collapse multiple consecutive whitespace spaces while preserving text
        s = re.sub(r" {2,}", " ", s)
        return s.strip()

    def _transfer_selection_to_chat(self):
        """Transfer selected cell coordinates, values, and formulas to AI Sidebar."""
        (min_r, min_c), (max_r, max_c) = self.grid_widget.get_selected_range()
        notepad = self.winfo_toplevel()
        ai_sidebar = getattr(notepad, "ai_sidebar", None)
        if not ai_sidebar:
            messagebox.showwarning("AI Chat", "AI Chat sidebar is not active.", parent=self)
            return

        if not getattr(notepad, "ai_sidebar_visible", False):
            notepad._toggle_ai_sidebar()

        r_name = f"{cell_to_ref(min_r, min_c)}:{cell_to_ref(max_r, max_c)}"
        lines = [f"[Spreadsheet Range: {r_name}]"]
        for r in range(min_r, max_r + 1):
            row_parts = []
            for c in range(min_c, max_c + 1):
                raw = self.engine.get_raw(r, c)
                val = self.engine.get_value(r, c)
                coord = cell_to_ref(r, c)
                clean_raw = self._sanitize_cell_for_markdown(raw)
                clean_val = self._sanitize_cell_for_markdown(val)
                if str(raw).startswith("="):
                    row_parts.append(f"{coord}: {clean_raw} => {clean_val}")
                elif clean_raw:
                    row_parts.append(f"{coord}: {clean_raw}")
                else:
                    row_parts.append(f"{coord}: [empty]")
            lines.append(" | ".join(row_parts))
        lines.append("[End Range]")

        snippet = "\n".join(lines)
        ai_sidebar.set_pending_selection(snippet, f"{cell_to_ref(min_r, min_c)}", f"{cell_to_ref(max_r, max_c)}")
        notepad._set_status(f"Transferred spreadsheet range {r_name} to AI chat")

    def _ask_ai_about_selection(self):
        self._transfer_selection_to_chat()
        notepad = self.winfo_toplevel()
        ai_sidebar = getattr(notepad, "ai_sidebar", None)
        if ai_sidebar and hasattr(ai_sidebar, "input_text"):
            ai_sidebar.input_text.insert(tk.END, "Please analyze the selected rows/columns and summarize key insights or anomalies:")
            ai_sidebar.input_text.focus_set()

    # -------------------------------------------------------------------------
    # AI Context Generation (Include Document)
    # -------------------------------------------------------------------------

    def get_ai_context(self) -> str:
        """Serialize complete spreadsheet state, structure, and formulas for AI LLM."""
        populated = list(self.engine.raw_cells.keys())
        lines = []
        name = self.get_display_name()
        lines.append(f"# Spreadsheet: {name}")

        (sel_min_r, sel_min_c), (sel_max_r, sel_max_c) = self.grid_widget.get_selected_range()
        sel_coord = f"{cell_to_ref(sel_min_r, sel_min_c)}:{cell_to_ref(sel_max_r, sel_max_c)}"
        lines.append(f"Active Selection: {sel_coord}")

        if not populated and (sel_min_r, sel_min_c) == (0, 0) and (sel_max_r, sel_max_c) == (0, 0):
            lines.append("[Spreadsheet is currently empty]")
        else:
            if populated:
                pop_min_r = min(r for r, c in populated)
                pop_max_r = max(r for r, c in populated)
                pop_min_c = min(c for r, c in populated)
                pop_max_c = max(c for r, c in populated)
                if sel_max_r > sel_min_r or sel_max_c > sel_min_c:
                    min_r = min(pop_min_r, sel_min_r)
                    max_r = max(pop_max_r, sel_max_r)
                    min_c = min(pop_min_c, sel_min_c)
                    max_c = max(pop_max_c, sel_max_c)
                else:
                    min_r, max_r, min_c, max_c = pop_min_r, pop_max_r, pop_min_c, pop_max_c
            else:
                min_r, max_r, min_c, max_c = sel_min_r, sel_max_r, sel_min_c, sel_max_c

            lines.append(f"Dimensions: Rows {min_r + 1} to {max_r + 1}, Columns {col_index_to_letter(min_c)} to {col_index_to_letter(max_c)}")
            lines.append("")

            headers = ["Row"] + [col_index_to_letter(c) for c in range(min_c, max_c + 1)]
            lines.append("| " + " | ".join(headers) + " |")
            lines.append("| " + " | ".join(["---"] * len(headers)) + " |")

            formula_map = []
            for r in range(min_r, max_r + 1):
                row_items = [str(r + 1)]
                for c in range(min_c, max_c + 1):
                    raw = self.engine.get_raw(r, c)
                    val = self.engine.get_value(r, c)
                    if str(raw).startswith("="):
                        clean_raw = self._sanitize_cell_for_markdown(raw)
                        clean_val = self._sanitize_cell_for_markdown(val)
                        formula_map.append(f"- {cell_to_ref(r, c)}: `{clean_raw}` => {clean_val}")
                    val_str = self._sanitize_cell_for_markdown(val)
                    row_items.append(val_str)
                lines.append("| " + " | ".join(row_items) + " |")

            if formula_map:
                lines.append("")
                lines.append("### Active Formulas:")
                lines.extend(formula_map)

        lines.append("")
        lines.append("### Instructions for Editing or Populating the Spreadsheet:")
        lines.append("To insert, update, evaluate, or calculate cells, provide a fenced `spreadsheet-edits` block.")
        lines.append("Formatting rules:")
        lines.append("1. Write each cell update on its own line: `CELL: VALUE_OR_FORMULA`")
        lines.append("2. For row-by-row grading, evaluation, or data filling:")
        lines.append("   - Use sample grades and feedback already present in previous rows to guide your scoring criteria, scale, and feedback cadence.")
        lines.append("   - Emit updates ONLY for the cells that need to be populated or updated (e.g., target score and feedback columns like C3 and D3).")
        lines.append("   - Do NOT re-emit or overwrite existing question, response, or sample evaluation cells unless explicitly asked.")
        lines.append("   - Keep each cell value on a single line.")
        lines.append("3. Examples:")
        lines.append("```spreadsheet-edits")
        lines.append("C3: 0.8")
        lines.append("D3: Accurate response addressing all key criteria.")
        lines.append("C4: 0.5")
        lines.append("D4: Missing the secondary explanation required by the rubric.")
        lines.append("D11: =AVERAGE(C2:C10)")
        lines.append("```")
        return "\n".join(lines)

    # -------------------------------------------------------------------------
    # Polymorphic Interface with DocumentTab
    # -------------------------------------------------------------------------

    def get_display_name(self) -> str:
        if self.file_path:
            return os.path.basename(self.file_path)
        return "Untitled Sheet"

    def get_content(self) -> str:
        """Serialize sheet state to JSON string for session caching."""
        if getattr(self.grid_widget, "is_editing", False):
            self.grid_widget.commit_inline_edit()
        data = {
            "type": "spreadsheet",
            "cells": {f"{r},{c}": val for (r, c), val in self.engine.raw_cells.items()},
            "col_widths": self.grid_widget.col_widths,
            "row_heights": self.grid_widget.row_heights,
            "styles": {f"{r},{c}": s for (r, c), s in self.engine.cell_styles.items()},
            "freeze_top_row": self.grid_widget.freeze_top_row,
            "default_wrap": self.default_wrap,
        }
        return json.dumps(data, indent=2)

    def _reset_sheet_state(self) -> None:
        """Clear cells, styles, geometry, freeze/wrap flags, and undo history before loading new content."""
        self.engine.raw_cells.clear()
        self.engine.cell_styles.clear()
        self.grid_widget.col_widths = {}
        self.grid_widget.row_heights = {}
        self.grid_widget.freeze_top_row = False
        self.default_wrap = False
        self.grid_widget._undo_stack.clear()
        self.grid_widget._redo_stack.clear()
        if hasattr(self, "b_freeze"):
            self.b_freeze.config(text="❄ Freeze")
        if hasattr(self, "b_wrap"):
            self.b_wrap.config(text="↵ Wrap")

    def set_content(self, content_str: str, delimiter: Optional[str] = None):
        """Restore sheet state from JSON or CSV/TSV string (explicit *delimiter* overrides auto-detection)."""
        if not content_str.strip():
            self._reset_sheet_state()
            self.engine.recalculate_all()
            self.grid_widget.recompute_bounds()
            self.grid_widget.redraw()
            return
        if delimiter is None and content_str.strip().startswith("{"):
            try:
                data = json.loads(content_str)
                if isinstance(data, dict) and data.get("type") == "spreadsheet":
                    self.engine.raw_cells.clear()
                    self.engine.cell_styles.clear()
                    for k, val in data.get("cells", {}).items():
                        r, c = map(int, k.split(","))
                        self.engine.set_cell(r, c, val)
                    self.grid_widget.col_widths = {int(k): v for k, v in data.get("col_widths", {}).items()}
                    self.grid_widget.row_heights = {int(k): v for k, v in data.get("row_heights", {}).items()}
                    for k, s in data.get("styles", {}).items():
                        r, c = map(int, k.split(","))
                        self.engine.cell_styles[(r, c)] = s
                    self.grid_widget.freeze_top_row = bool(data.get("freeze_top_row", False))
                    self.default_wrap = bool(data.get("default_wrap", False))
                    if hasattr(self, "b_freeze"):
                        self.b_freeze.config(text="❄ Frozen ✓" if self.grid_widget.freeze_top_row else "❄ Freeze")
                    if hasattr(self, "b_wrap"):
                        self.b_wrap.config(text="↵ Wrap ✓" if self.default_wrap else "↵ Wrap")
                    self.engine.recalculate_all()
                    self.grid_widget.recompute_bounds()
                    self.grid_widget.redraw()
                    return
            except json.JSONDecodeError as exc:
                if '"type"' in content_str and "spreadsheet" in content_str:
                    raise ValueError(f"Corrupt spreadsheet JSON: {exc}") from exc
            except Exception:
                pass

        self._reset_sheet_state()
        if delimiter is not None:
            delim = delimiter
        else:
            delim = "\t" if "\t" in content_str and (content_str.count("\t") >= content_str.count(",")) else ","
        reader = csv.reader(io.StringIO(content_str), delimiter=delim)
        for r, row in enumerate(reader):
            for c, val in enumerate(row):
                if val != "":
                    self.engine.set_cell(r, c, val)
        self.engine.recalculate_all()
        self.grid_widget.recompute_bounds()
        self.grid_widget.redraw()

    def set_zoom(self, zoom_factor: float):
        """Polymorphic hook for main notepad zoom."""
        self.grid_widget.set_zoom(zoom_factor)

    def apply_page_settings(self, *args, **kwargs):
        """Polymorphic no-op for DocumentTab page layout."""
        pass

    def set_wrap(self, wrap: bool):
        """Toggle sheet-level word wrap and redraw."""
        self.default_wrap = bool(wrap)
        if hasattr(self, "b_wrap"):
            self.b_wrap.config(text="↵ Wrap ✓" if self.default_wrap else "↵ Wrap")
        self.grid_widget.recompute_bounds()
        self.grid_widget.redraw()
        self._notify_status(f"Sheet word wrap {'enabled' if self.default_wrap else 'disabled'}")

    def apply_desk_color(self, color: str):
        """Polymorphic no-op for DocumentTab desk color in focus mode."""
        pass

    def center_cursor_vertically(self):
        """Polymorphic no-op for typewriter scrolling."""
        pass

    def _apply_syntax_highlighting(self):
        """Polymorphic no-op for syntax highlighting debouncer."""
        pass

    def switch_mode(self, mode: str, theme: Optional[Dict] = None):
        """Polymorphic no-op for Source/Visual mode toggling."""
        pass

    def apply_theme(self, theme: Dict):
        self.theme = theme
        self.grid_widget.theme = theme
        self.grid_widget._accent_color = theme.get("accent_purple", "#5b21b6")
        self._apply_formula_bar_theme()
        self.grid_widget.redraw()

    def undo(self):
        self.grid_widget.undo()

    def redo(self):
        self.grid_widget.redo()

    def cut(self):
        self.grid_widget.cut_selection()

    def copy(self):
        self.grid_widget.copy_selection()

    def paste(self):
        self.grid_widget.paste_clipboard()

    def select_all(self):
        self.grid_widget.select_all_cells()


# =============================================================================
# Spreadsheet Patch Parser & Diff Dialog
# =============================================================================

class SpreadsheetPatchParser:
    """Extract cell modifications and formulas from AI messages."""

    _SPECIFIC_BLOCK_RE = re.compile(
        r"```(?:spreadsheet-edits|spreadsheet|excel)[^\n]*\r?\n(.*?)(?:\r?\n[ \t]*```|```$)",
        re.DOTALL | re.IGNORECASE
    )
    _GENERIC_BLOCK_RE = re.compile(
        r"```(?:csv|tsv|markdown|table|json)?[^\n]*\r?\n(.*?)(?:\r?\n[ \t]*```|```$)",
        re.DOTALL | re.IGNORECASE
    )
    _CLEAR_LINE_RE = re.compile(r"^\s*(?:[-*\u2022]\s+)?CLEAR\s+((?:(?:'(?:''|[^'])+'|[A-Za-z0-9_.-]+)!)?[A-Za-z]{1,3}[1-9][0-9]*(?::[A-Za-z]{1,3}[1-9][0-9]*)?)\s*$", re.IGNORECASE)
    _RANGE_LINE_RE = re.compile(r"^\s*(?:[-*•]\s+)?(?:SET\s+)?((?:(?:'(?:''|[^'])+'|[A-Za-z0-9_.-]+)!)?[A-Za-z]{1,3}[1-9][0-9]*):([A-Za-z]{1,3}[1-9][0-9]*)\s*[:=]\s*(.+)$", re.IGNORECASE)
    _LINE_RE = re.compile(r"^\s*(?:[-*•]\s+)?(?:SET\s+)?((?:(?:'(?:''|[^'])+'|[A-Za-z0-9_.-]+)!)?[A-Za-z]{1,3}[1-9][0-9]*)\s*[:=]\s*(.+)$", re.IGNORECASE)
    _SHEET_QUAL_REF_RE = re.compile(r"^\s*(?:'((?:''|[^'])+)'|([A-Za-z0-9_.-]+))!(.+?)\s*$")

    @staticmethod
    def split_sheet_qualified_ref(ref_str: str) -> Tuple[Optional[str], str]:
        """Split optional 'Sheet!Ref' into (sheet_name_or_None, uppercased_ref)."""
        m = SpreadsheetPatchParser._SHEET_QUAL_REF_RE.match(ref_str)
        if m:
            sheet = m.group(1).replace("''", "'") if m.group(1) is not None else m.group(2)
            return sheet, m.group(3).upper()
        return None, ref_str.strip().upper()
    _NUMERIC_LIKE_RE = re.compile(
        r"^[+-]?\$?(?:\d{1,3}(?:,\d{3})+|\d+|\.\d+)(?:\.\d+)?(?:[eE][+-]?\d+)?%?$"
    )
    _EXCEL_ERR_AT_RE = re.compile(r"^#(?:REF!|DIV/0!|VALUE!|NAME\?|CIRC!|N/A|ERROR!)")

    @classmethod
    def _strip_formula_comment(cls, expr: str) -> str:
        """Strip trailing '# comment' text outside quoted strings and Excel error tokens."""
        in_quote = None
        i = 0
        n = len(expr)
        while i < n:
            ch = expr[i]
            if in_quote is not None:
                if ch == "\\":
                    i += 2
                    continue
                if ch == in_quote:
                    in_quote = None
            else:
                if ch in ('"', "'"):
                    in_quote = ch
                elif ch == "#":
                    if not cls._EXCEL_ERR_AT_RE.match(expr[i:]):
                        return expr[:i].strip()
            i += 1
        return expr.strip()

    @classmethod
    def _find_specific_blocks(cls, text: str) -> List[str]:
        blocks = cls._SPECIFIC_BLOCK_RE.findall(text)
        if not blocks:
            fallback_re = re.compile(r"```(?:spreadsheet-edits|spreadsheet|excel)\s*(.*?)\s*```", re.DOTALL | re.IGNORECASE)
            blocks = fallback_re.findall(text)
        return blocks

    @classmethod
    def _find_generic_blocks(cls, text: str) -> List[str]:
        blocks = cls._GENERIC_BLOCK_RE.findall(text)
        if not blocks:
            fallback_re = re.compile(r"```(?:csv|tsv|markdown|table|json)?\s*(.*?)\s*```", re.DOTALL | re.IGNORECASE)
            blocks = fallback_re.findall(text)
        return blocks

    @staticmethod
    def _extract_col_letter(header: str) -> Optional[str]:
        h = header.strip()
        if not h:
            return None
        # Exact column letter e.g. "C" or "AA"
        if re.match(r"^[A-Za-z]{1,2}$", h):
            return h.upper()
        # Look for (C) or [C]
        m = re.search(r"[\(\[]\s*([A-Za-z]{1,2})\s*[\)\]]", h)
        if m:
            return m.group(1).upper()
        # Look for "Col C", "Column C", "Col. C"
        m = re.search(r"\bcol(?:umn)?\.?\s*([A-Za-z]{1,2})\b", h, re.IGNORECASE)
        if m:
            return m.group(1).upper()
        return None

    @staticmethod
    def _clean_patch_value(val: str) -> str:
        """Strip wrapper quotes, spurious leading equals from prose, and normalize whitespace."""
        v = val.strip()
        if not v:
            return ""
        if v.lower() in ("<clear>", "(clear)", "(empty)"):
            return ""
        # Strip outer matching quotes if not an Excel formula
        if not v.startswith("="):
            if len(v) >= 2 and v.startswith('"') and v.endswith('"'):
                v = v[1:-1].strip().replace('\\"', '"')
            elif len(v) >= 2 and v.startswith("'") and v.endswith("'") and not v.startswith("'="):
                v = v[1:-1].strip().replace("\\'", "'")
        else:
            # Starts with "="
            # Strip trailing '# comment' before ast.parse so comments aren't silently accepted
            # and verify this is a genuine formula rather than prose with a leading '='
            is_formula = False
            clean_expr = ""
            try:
                expr = SpreadsheetPatchParser._strip_formula_comment(v[1:].strip())
                if expr:
                    prep = preprocess_excel_formula(expr)
                    ast.parse(prep, mode="eval")
                    is_formula = True
                    clean_expr = expr
            except Exception:
                is_formula = False

            if is_formula:
                v = "=" + clean_expr
            else:
                # If it has leading '= ' or '==' or looks like prose, strip spurious leading '='
                stripped = re.sub(r"^=+\s*", "", v)
                if stripped:
                    v = stripped
        return v

    @classmethod
    def parse_patches(cls, ai_text: str) -> Dict[str, str]:
        """Extract mapping of 'A1' -> 'new_value_or_formula' from AI text."""
        patches = {}
        specific_blocks = cls._find_specific_blocks(ai_text)
        if specific_blocks:
            sources = specific_blocks
            is_specific = True
        else:
            generic_blocks = cls._find_generic_blocks(ai_text)
            sources = generic_blocks if generic_blocks else [ai_text]
            is_specific = False

        for block in sources:
            stripped_block = block.strip()
            if stripped_block.startswith("{") and stripped_block.endswith("}"):
                try:
                    obj = json.loads(stripped_block)
                except Exception:
                    obj = None
                if isinstance(obj, dict):
                    if len(obj) == 1:
                        only_key, only_val = next(iter(obj.items()))
                        if str(only_key).lower() in ("edits", "cells", "patches") and isinstance(only_val, dict):
                            obj = only_val
                    json_patches: Dict[str, str] = {}
                    for k, v in obj.items():
                        k_str = str(k).strip()
                        sheet, inner_ref = cls.split_sheet_qualified_ref(k_str)
                        parsed_ref = parse_cell_ref(inner_ref)
                        if parsed_ref is not None:
                            ref_out = cell_to_ref(parsed_ref[0], parsed_ref[1])
                            key_out = f"{sheet}!{ref_out}" if sheet is not None else ref_out
                            json_patches[key_out] = cls._clean_patch_value("" if v is None else str(v))
                        else:
                            rng = parse_range_ref(inner_ref)
                            if rng and isinstance(v, list):
                                (min_r, min_c), (max_r, max_c) = rng
                                num_cells = (max_r - min_r + 1) * (max_c - min_c + 1)
                                if len(v) == num_cells:
                                    idx = 0
                                    for r in range(min_r, max_r + 1):
                                        for c in range(min_c, max_c + 1):
                                            item = v[idx]
                                            idx += 1
                                            ref_out = cell_to_ref(r, c)
                                            key_out = f"{sheet}!{ref_out}" if sheet is not None else ref_out
                                            json_patches[key_out] = cls._clean_patch_value("" if item is None else str(item))
                    if json_patches:
                        patches.update(json_patches)
                        continue

            lines = [l.strip() for l in block.splitlines()]

            # 1. Parse individual cell lines (CELL: VALUE or RANGE: VALUE)
            block_line_patches = {}
            last_single_coord = None
            for line in lines:
                if not line:
                    last_single_coord = None
                    continue
                # If line is a markdown table row, reset continuation
                if line.startswith("|") and line.endswith("|"):
                    last_single_coord = None
                    continue
                # If line is a markdown heading/comment (# Comment or // Comment), reset continuation
                if re.match(r"^#{1,6}\s+", line) or line.startswith("//"):
                    last_single_coord = None
                    continue

                m_clear = cls._CLEAR_LINE_RE.match(line)
                if m_clear:
                    last_single_coord = None
                    sheet, target = cls.split_sheet_qualified_ref(m_clear.group(1))
                    if ":" in target:
                        rng = parse_range_ref(target)
                        if rng:
                            (min_r, min_c), (max_r, max_c) = rng
                            for r in range(min_r, max_r + 1):
                                for c in range(min_c, max_c + 1):
                                    ref_out = cell_to_ref(r, c)
                                    key_out = f"{sheet}!{ref_out}" if sheet is not None else ref_out
                                    block_line_patches[key_out] = ""
                    else:
                        parsed = parse_cell_ref(target)
                        if parsed:
                            ref_out = cell_to_ref(parsed[0], parsed[1])
                            key_out = f"{sheet}!{ref_out}" if sheet is not None else ref_out
                            block_line_patches[key_out] = ""
                    continue

                m_range = cls._RANGE_LINE_RE.match(line)
                if m_range:
                    last_single_coord = None
                    sheet, c1_str = cls.split_sheet_qualified_ref(m_range.group(1))
                    c2_str = m_range.group(2).upper()
                    rhs = m_range.group(3).strip()
                    p1 = parse_cell_ref(c1_str)
                    p2 = parse_cell_ref(c2_str)
                    if p1 and p2:
                        min_r = min(p1[0], p2[0])
                        max_r = max(p1[0], p2[0])
                        min_c = min(p1[1], p2[1])
                        max_c = max(p1[1], p2[1])
                        filled_list = False
                        if rhs.startswith("[") and rhs.endswith("]"):
                            try:
                                arr = json.loads(rhs)
                            except Exception:
                                arr = None
                            if isinstance(arr, list) and len(arr) == (max_r - min_r + 1) * (max_c - min_c + 1):
                                idx = 0
                                for r in range(min_r, max_r + 1):
                                    for c in range(min_c, max_c + 1):
                                        item = arr[idx]
                                        idx += 1
                                        ref_out = cell_to_ref(r, c)
                                        key_out = f"{sheet}!{ref_out}" if sheet is not None else ref_out
                                        block_line_patches[key_out] = cls._clean_patch_value("" if item is None else str(item))
                                filled_list = True
                        if not filled_list:
                            val = cls._clean_patch_value(rhs)
                            for r in range(min_r, max_r + 1):
                                for c in range(min_c, max_c + 1):
                                    dr = r - p1[0]
                                    dc = c - p1[1]
                                    shifted = shift_formula_references(val, dr, dc) if val.startswith("=") else val
                                    ref_out = cell_to_ref(r, c)
                                    key_out = f"{sheet}!{ref_out}" if sheet is not None else ref_out
                                    block_line_patches[key_out] = shifted
                    continue

                m = cls._LINE_RE.match(line)
                if m:
                    sheet, inner_coord = cls.split_sheet_qualified_ref(m.group(1))
                    raw_val = m.group(2).strip()
                    parsed = parse_cell_ref(inner_coord)
                    if parsed:
                        norm_ref = cell_to_ref(parsed[0], parsed[1])
                        coord = f"{sheet}!{norm_ref}" if sheet is not None else norm_ref
                        block_line_patches[coord] = raw_val
                        last_single_coord = coord
                    else:
                        last_single_coord = None
                    continue

                # Continuation line for the preceding single cell (only for unquoted prose text)
                if last_single_coord is not None and last_single_coord in block_line_patches:
                    prev_val = block_line_patches[last_single_coord].strip()
                    is_closed_quote = len(prev_val) >= 2 and (
                        (prev_val.startswith('"') and prev_val.endswith('"'))
                        or (prev_val.startswith("'") and prev_val.endswith("'"))
                    )
                    if prev_val.startswith("=") or cls._NUMERIC_LIKE_RE.match(prev_val) or is_closed_quote:
                        last_single_coord = None
                    else:
                        clean_cont = line.strip()
                        if clean_cont:
                            block_line_patches[last_single_coord] += " " + clean_cont

            # If explicit cell lines were found, prioritize them and avoid table fallbacks
            if block_line_patches:
                for k, v in block_line_patches.items():
                    patches[k] = cls._clean_patch_value(v)
                continue

            # 2. Table parsing (only if no explicit cell lines found in this block)
            table_lines = [l for l in lines if l.startswith("|") and l.endswith("|")]
            if len(table_lines) >= 2:
                hdr_raw_parts = [p.strip() for p in re.split(r"(?<!\\)\|", table_lines[0])[1:-1]]
                hdr_parts = [p.replace(r"\|", "|").strip() for p in hdr_raw_parts]
                data_rows = []
                for tl in table_lines[1:]:
                    raw_parts = [p.strip() for p in re.split(r"(?<!\\)\|", tl)[1:-1]]
                    if raw_parts and not all(re.match(r"^:?-+:?$", p) for p in raw_parts):
                        cleaned_parts = [cls._clean_patch_value(p.replace(r"\|", "|").strip()) for p in raw_parts]
                        data_rows.append(cleaned_parts)

                # Format A: | Cell | Value |
                if len(hdr_parts) == 2 and hdr_parts[0].lower() in ("cell", "coord", "coordinate", "ref"):
                    for row in data_rows:
                        if len(row) >= 2 and parse_cell_ref(row[0].upper()):
                            patches[row[0].upper()] = row[1]
                # Format B: | Row | C | D | or | Row | Score (C) | Feedback (D) |
                elif len(hdr_parts) > 1 and hdr_parts[0].lower() in ("row", "r", "#"):
                    col_letters = [cls._extract_col_letter(h) for h in hdr_parts[1:]]
                    for row in data_rows:
                        if not row:
                            continue
                        try:
                            r_num = int(row[0])
                        except ValueError:
                            continue
                        for col_idx, c_letter in enumerate(col_letters):
                            if c_letter and col_idx + 1 < len(row):
                                val = row[col_idx + 1]
                                patches[f"{c_letter}{r_num}"] = val
                # Format C: Full grid replacement only if inside a specific spreadsheet block
                elif data_rows and is_specific:
                    for c_offset, h_val in enumerate(hdr_parts):
                        c_letter = col_index_to_letter(c_offset)
                        patches[f"{c_letter}1"] = h_val
                    for r_offset, row in enumerate(data_rows):
                        for c_offset, val in enumerate(row):
                            c_letter = col_index_to_letter(c_offset)
                            patches[f"{c_letter}{r_offset + 2}"] = val

        return patches


class SpreadsheetDiffDialog(_TK_TOPLEVEL_BASE):
    """Side-by-side or tabular preview dialog for reviewing proposed AI spreadsheet changes."""

    def __init__(self, parent, tab: SpreadsheetTab, patches: Dict[str, str], on_apply: Optional[Callable] = None):
        super().__init__(parent)
        self.parent = parent
        self.tab = tab
        self.patches = patches
        self.on_apply = on_apply
        self.result = False

        self.title("Review AI Spreadsheet Changes")
        self.geometry("720x520")
        self.resizable(True, True)
        self.minsize(600, 440)
        self.transient(parent)
        self.grab_set()

        self._setup_ui()

        # Center on parent with auto-fitting geometry
        self.update_idletasks()
        try:
            req_w = max(720, self.winfo_reqwidth() + 24)
            req_h = max(520, self.winfo_reqheight() + 24)
            x = parent.winfo_rootx() + (parent.winfo_width() - req_w) // 2
            y = parent.winfo_rooty() + (parent.winfo_height() - req_h) // 2
            self.geometry(f"{req_w}x{req_h}+{max(10, x)}+{max(10, y)}")
        except Exception:
            pass

    def _setup_ui(self):
        main_frame = ttk.Frame(self, padding=12)
        main_frame.pack(fill=tk.BOTH, expand=True)

        top_ctrl_frame = ttk.Frame(main_frame)
        top_ctrl_frame.pack(fill=tk.X, pady=(0, 8))

        header_lbl = ttk.Label(
            top_ctrl_frame,
            text=f"The AI proposed {len(self.patches)} cell edit(s). Select the changes to apply:",
            font=("Segoe UI", 10, "bold")
        )
        header_lbl.pack(side=tk.LEFT)

        self.var_only_empty = tk.BooleanVar(value=False)
        self.cb_only_empty = ttk.Checkbutton(
            top_ctrl_frame,
            text="Target empty cells only (protect populated cells)",
            variable=self.var_only_empty,
            command=self._on_toggle_empty_only
        )
        self.cb_only_empty.pack(side=tk.RIGHT)

        # Treeview table of proposed changes
        columns = ("apply", "cell", "old_val", "new_val", "computed")
        self.tree = ttk.Treeview(main_frame, columns=columns, show="headings", height=12)
        self.tree.heading("apply", text="Apply")
        self.tree.heading("cell", text="Cell")
        self.tree.heading("old_val", text="Current Formula / Value")
        self.tree.heading("new_val", text="Proposed Formula / Value")
        self.tree.heading("computed", text="Computed Preview")

        self.tree.column("apply", width=60, anchor="center")
        self.tree.column("cell", width=70, anchor="center")
        self.tree.column("old_val", width=150, anchor="w")
        self.tree.column("new_val", width=170, anchor="w")
        self.tree.column("computed", width=150, anchor="w")

        scroll = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(fill=tk.BOTH, expand=True)

        # Temporary engine to calculate computed preview
        temp_engine = FormulaEngine()
        temp_engine.raw_cells = dict(self.tab.engine.raw_cells)
        for coord_str, val in self.patches.items():
            pos = parse_cell_ref(coord_str)
            if pos:
                temp_engine.set_cell(pos[0], pos[1], val)
        temp_engine.recalculate_all()

        def _coord_sort_key(item: Tuple[str, Any]) -> Tuple[int, int]:
            coord = item[0]
            pos = parse_cell_ref(coord)
            return pos if pos else (999999, 999999)

        self.row_checked: Dict[str, bool] = {}
        for coord_str, new_val in sorted(self.patches.items(), key=_coord_sort_key):
            pos = parse_cell_ref(coord_str)
            old_val = str(self.tab.engine.get_raw(pos[0], pos[1])) if pos else ""
            comp_val = str(temp_engine.get_value(pos[0], pos[1])) if pos else ""

            # Check by default only if proposed value differs from current value
            is_checked = (old_val != new_val)
            mark = "☑" if is_checked else "☐"

            item_id = self.tree.insert("", tk.END, values=(mark, coord_str, old_val, new_val, comp_val))
            self.row_checked[item_id] = is_checked

        self.tree.bind("<Button-1>", self._on_tree_click)

        # Action Buttons
        btn_frame = ttk.Frame(main_frame, padding=(0, 10, 0, 0))
        btn_frame.pack(fill=tk.X)

        b_empty = ttk.Button(btn_frame, text="Select Empty Only", command=self._select_empty_only)
        b_empty.pack(side=tk.LEFT, padx=4)
        ToolTip(b_empty, "Check only cells that are currently empty (protects existing data and sample rows)")

        b_select_all = ttk.Button(btn_frame, text="Select All", command=self._select_all)
        b_select_all.pack(side=tk.LEFT, padx=4)
        ToolTip(b_select_all, "Check all proposed changes")

        b_clear = ttk.Button(btn_frame, text="Clear All", command=self._clear_all)
        b_clear.pack(side=tk.LEFT, padx=4)
        ToolTip(b_clear, "Uncheck all proposed changes")

        b_cancel = ttk.Button(btn_frame, text="Cancel", command=self.destroy)
        b_cancel.pack(side=tk.RIGHT, padx=4)
        ToolTip(b_cancel, "Discard all proposed AI changes")

        b_all = ttk.Button(btn_frame, text="Accept All", command=self._accept_all)
        b_all.pack(side=tk.RIGHT, padx=4)
        ToolTip(b_all, "Check all proposed changes and apply immediately")

        b_apply = ttk.Button(btn_frame, text="⚡ Apply Selected", command=self._apply_selected, style="Toolbar.TButton")
        b_apply.pack(side=tk.RIGHT, padx=4)
        ToolTip(b_apply, "Apply checked changes to the active spreadsheet")

    def _on_tree_click(self, event):
        item_id = self.tree.identify_row(event.y)
        col = self.tree.identify_column(event.x)
        if item_id and col == "#1":  # Clicked 'apply' column
            is_checked = self.row_checked.get(item_id, True)
            self.row_checked[item_id] = not is_checked
            mark = "☑" if not is_checked else "☐"
            vals = list(self.tree.item(item_id, "values"))
            vals[0] = mark
            self.tree.item(item_id, values=vals)

    def _on_toggle_empty_only(self):
        only_empty = self.var_only_empty.get()
        for item_id in self.tree.get_children():
            vals = list(self.tree.item(item_id, "values"))
            old_val = vals[2]
            new_val = vals[3]
            if only_empty:
                should_check = (old_val == "")
            else:
                should_check = (old_val != new_val)
            self.row_checked[item_id] = should_check
            vals[0] = "☑" if should_check else "☐"
            self.tree.item(item_id, values=vals)

    def _select_all(self):
        self.var_only_empty.set(False)
        for item_id in self.tree.get_children():
            self.row_checked[item_id] = True
            vals = list(self.tree.item(item_id, "values"))
            vals[0] = "☑"
            self.tree.item(item_id, values=vals)

    def _select_empty_only(self):
        self.var_only_empty.set(True)
        self._on_toggle_empty_only()

    def _clear_all(self):
        self.var_only_empty.set(False)
        for item_id in self.tree.get_children():
            self.row_checked[item_id] = False
            vals = list(self.tree.item(item_id, "values"))
            vals[0] = "☐"
            self.tree.item(item_id, values=vals)

    def _accept_all(self):
        for item_id in self.tree.get_children():
            self.row_checked[item_id] = True
            vals = list(self.tree.item(item_id, "values"))
            vals[0] = "☑"
            self.tree.item(item_id, values=vals)
        self._apply_selected()

    def _apply_selected(self):
        selected_patches = {}
        for item_id, checked in self.row_checked.items():
            if checked:
                vals = self.tree.item(item_id, "values")
                coord = vals[1]
                new_val = vals[3]
                selected_patches[coord] = new_val

        if not selected_patches:
            messagebox.showinfo("Spreadsheet Edits", "No cell edits were selected to apply.", parent=self)
            return

        if self.on_apply:
            self.on_apply(selected_patches)
        elif self.tab:
            for coord, val in selected_patches.items():
                pos = parse_cell_ref(coord)
                if pos:
                    self.tab.engine.set_cell(pos[0], pos[1], val)
            self.tab.engine.recalculate_all()
            self.tab.grid_widget.recompute_bounds()
            self.tab.grid_widget.redraw()

        self.destroy()


# =============================================================================
# Spreadsheet File I/O Helpers
# =============================================================================

def _extract_xlsx_rgb(color_obj) -> Optional[str]:
    """Extract normalized '#rrggbb' color from an openpyxl Color object when explicit RGB."""
    if color_obj is None or getattr(color_obj, "type", None) != "rgb":
        return None
    rgb = str(getattr(color_obj, "rgb", "") or "").strip()
    if len(rgb) == 8 and rgb != "00000000":
        return _normalize_hex_color("#" + rgb[2:])
    if len(rgb) == 6:
        return _normalize_hex_color("#" + rgb)
    return None


_XLSX_NUMBER_RE = re.compile(r"^-?(0|[1-9][0-9]*)(\.[0-9]+)?([eE][+-]?[0-9]+)?$")


def _xlsx_value_from_raw(raw: Any) -> Any:
    """Convert raw cell text to a native Excel value (numbers numeric, formulas preserved, leading ' = explicit text)."""
    if not isinstance(raw, str):
        return raw
    if raw.startswith("="):
        return raw
    if raw.startswith("'"):
        return raw[1:]
    if _XLSX_NUMBER_RE.match(raw.strip()):
        try:
            txt = raw.strip()
            if re.fullmatch(r"-?(0|[1-9][0-9]*)", txt):
                return int(txt)
            val = float(txt)
            return val if math.isfinite(val) else raw
        except ValueError:
            return raw
    return raw


def open_spreadsheet_file(filepath: str, tab: SpreadsheetTab) -> bool:
    """Load an existing file (.csv, .tsv, .xlsx, .mdsheet) into SpreadsheetTab."""
    if not os.path.exists(filepath):
        return False

    ext = os.path.splitext(filepath)[1].lower()

    if ext == ".xlsx" and OPENPYXL_AVAILABLE:
        wb = None
        try:
            wb = openpyxl.load_workbook(filepath, data_only=False)
            sheet = wb.active
            tab._reset_sheet_state()
            for r_idx, row in enumerate(sheet.iter_rows(values_only=False)):
                for c_idx, cell in enumerate(row):
                    if cell.value is not None:
                        tab.engine.set_cell(r_idx, c_idx, str(cell.value))
                    st: Dict[str, Any] = {}
                    fill = getattr(cell, "fill", None)
                    if fill is not None and getattr(fill, "fill_type", None) == "solid":
                        bg_hex = _extract_xlsx_rgb(getattr(fill, "fgColor", None)) or _extract_xlsx_rgb(getattr(fill, "start_color", None))
                        if bg_hex:
                            st["bg"] = bg_hex
                    fnt = getattr(cell, "font", None)
                    if fnt is not None:
                        if getattr(fnt, "bold", False):
                            st["bold"] = True
                        if getattr(fnt, "italic", False):
                            st["italic"] = True
                        ul = getattr(fnt, "underline", None)
                        if ul and ul != "none":
                            st["underline"] = True
                        fg_hex = _extract_xlsx_rgb(getattr(fnt, "color", None))
                        if fg_hex:
                            st["fg"] = fg_hex
                    al = getattr(cell, "alignment", None)
                    if al is not None:
                        horiz = getattr(al, "horizontal", None)
                        if horiz in ("left", "center", "right"):
                            st["align"] = horiz
                        if getattr(al, "wrap_text", False):
                            st["wrap"] = True
                    nf = str(getattr(cell, "number_format", "") or "")
                    if "$" in nf:
                        st["format"] = "currency"
                    elif "%" in nf:
                        st["format"] = "percent"
                    elif "0.00" in nf:
                        st["format"] = "fixed2"
                    if st:
                        tab.engine.cell_styles[(r_idx, c_idx)] = st
            tab.engine.recalculate_all()
            tab.grid_widget.recompute_bounds()
            tab.grid_widget.redraw()
            tab.file_path = filepath
            tab.is_modified = False
            return True
        except Exception as e:
            messagebox.showerror("Error", f"Failed to open Excel file:\n{e}", parent=tab)
            return False
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass

    elif ext in (".csv", ".tsv"):
        try:
            with open(filepath, "r", encoding="utf-8", errors="replace") as f:
                content = f.read()
            tab.set_content(content, delimiter="\t" if ext == ".tsv" else ",")
            tab.file_path = filepath
            tab.is_modified = False
            return True
        except Exception as e:
            messagebox.showerror("Error", f"Failed to read CSV/TSV file:\n{e}", parent=tab)
            return False

    elif ext == ".mdsheet":
        try:
            with open(filepath, "r", encoding="utf-8") as f:
                content = f.read()
            tab.set_content(content)
            tab.file_path = filepath
            tab.is_modified = False
            return True
        except Exception as e:
            messagebox.showerror("Error", f"Failed to read spreadsheet file:\n{e}", parent=tab)
            return False

    return False


def save_spreadsheet_file(tab: SpreadsheetTab, filepath: str) -> bool:
    """Save SpreadsheetTab contents to .csv, .tsv, .xlsx, or .mdsheet."""
    if getattr(tab.grid_widget, "is_editing", False):
        tab.grid_widget.commit_inline_edit()
    ext = os.path.splitext(filepath)[1].lower()

    if ext == ".xlsx" and OPENPYXL_AVAILABLE:
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            all_coords = set(tab.engine.raw_cells.keys()) | set(tab.engine.cell_styles.keys())
            for r, c in sorted(all_coords):
                ws_cell = ws.cell(row=r + 1, column=c + 1)
                if (r, c) in tab.engine.raw_cells:
                    ws_cell.value = _xlsx_value_from_raw(tab.engine.raw_cells[(r, c)])
                st = tab.engine.cell_styles.get((r, c), {})
                if not st:
                    continue
                bg_hex = _normalize_hex_color(st.get("bg"))
                if bg_hex and PatternFill is not None:
                    bg8 = "FF" + bg_hex.lstrip("#").upper()
                    ws_cell.fill = PatternFill(fill_type="solid", start_color=bg8, end_color=bg8)
                font_kwargs: Dict[str, Any] = {}
                if st.get("bold"):
                    font_kwargs["bold"] = True
                if st.get("italic"):
                    font_kwargs["italic"] = True
                if st.get("underline"):
                    font_kwargs["underline"] = "single"
                fg_hex = _normalize_hex_color(st.get("fg"))
                if fg_hex:
                    font_kwargs["color"] = "FF" + fg_hex.lstrip("#").upper()
                if font_kwargs and OpenpyxlFont is not None:
                    ws_cell.font = OpenpyxlFont(**font_kwargs)
                align_kwargs: Dict[str, Any] = {}
                if st.get("align") in ("left", "center", "right"):
                    align_kwargs["horizontal"] = st["align"]
                if st.get("wrap"):
                    align_kwargs["wrap_text"] = True
                if align_kwargs and OpenpyxlAlignment is not None:
                    ws_cell.alignment = OpenpyxlAlignment(**align_kwargs)
                fmt = st.get("format")
                if fmt == "currency":
                    ws_cell.number_format = "$#,##0.00"
                elif fmt == "percent":
                    ws_cell.number_format = "0.0%"
                elif fmt == "fixed2":
                    ws_cell.number_format = "#,##0.00"
            wb.save(filepath)
            tab.file_path = filepath
            tab.is_modified = False
            return True
        except Exception as e:
            messagebox.showerror("Save Error", f"Failed to save XLSX file:\n{e}", parent=tab)
            return False

    elif ext in (".csv", ".tsv"):
        try:
            delimiter = "\t" if ext == ".tsv" else ","
            populated = list(tab.engine.raw_cells.keys())
            max_r = max((r for r, c in populated), default=0)
            max_c = max((c for r, c in populated), default=0)

            with open(filepath, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f, delimiter=delimiter)
                for r in range(max_r + 1):
                    row_vals = [tab.engine.get_raw(r, c) for c in range(max_c + 1)]
                    writer.writerow(row_vals)
            tab.file_path = filepath
            tab.is_modified = False
            return True
        except Exception as e:
            messagebox.showerror("Save Error", f"Failed to save CSV file:\n{e}", parent=tab)
            return False

    elif ext == ".mdsheet":
        try:
            with open(filepath, "w", encoding="utf-8") as f:
                f.write(tab.get_content())
            tab.file_path = filepath
            tab.is_modified = False
            return True
        except Exception as e:
            messagebox.showerror("Save Error", f"Failed to save mdsheet file:\n{e}", parent=tab)
            return False

    return False
