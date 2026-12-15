"""PySide6 Spreadsheet View, Virtualized Formula Table Model, and AI Patch Preview.

Reuses the headless ``FormulaEngine``, coordinate utilities, and
``SpreadsheetPatchParser`` from ``spreadsheet_tab.py`` along with
``core.spreadsheet_io`` for Excel/CSV/TSV/mdsheet persistence.
"""

from __future__ import annotations

import copy
from time import perf_counter
from dataclasses import dataclass, field
import os
from pathlib import Path
import re
import sys
from typing import Any, Callable, Dict, Iterable, List, Optional, Set, Tuple

from PySide6.QtCore import (
    QAbstractTableModel,
    QEvent,
    QItemSelection,
    QItemSelectionModel,
    QModelIndex,
    QTimer,
    Qt,
    Signal,
)
from PySide6.QtGui import QBrush, QColor, QFont, QFontMetrics, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QColorDialog,
    QDialog,
    QDialogButtonBox,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMenu,
    QMessageBox,
    QPushButton,
    QTabBar,
    QTableView,
    QTableWidget,
    QTableWidgetItem,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

# Ensure project root is importable when running from qt_app/ or root.
_ROOT_DIR = str(Path(__file__).resolve().parent.parent)
if _ROOT_DIR not in sys.path:
    sys.path.insert(0, _ROOT_DIR)

from core.spreadsheet_io import (  # noqa: E402
    engine_to_markdown_table,
    load_spreadsheet_to_engine,
    load_workbook_to_engines,
    save_engine_to_spreadsheet,
    save_workbook_to_spreadsheet,
)
from core.safe_save import save_atomic
from core.sheet_tools import invalid_entry
from spreadsheet_tab import (  # noqa: E402
    rename_sheet_refs,
    FormulaEngine,
    SpreadsheetPatchParser,
    _adjust_formula_for_structural_edit,
    _normalize_hex_color,
    cell_to_ref,
    col_index_to_letter,
    col_letter_to_index,
    parse_cell_ref,
    parse_range_ref,
    shift_formula_references,
)


def format_cell_display(val: Any, style: Optional[Dict[str, Any]] = None) -> str:
    """Format an evaluated cell value according to ``FormulaEngine.cell_styles``."""
    if val is None or val == "":
        return ""
    st = style or {}
    fmt = st.get("format", "general")
    dec_places = st.get("decimal_places")

    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if fmt == "currency":
            dp = int(dec_places) if isinstance(dec_places, int) and dec_places >= 0 else 2
            if val < 0:
                return f"-${abs(val):,.{dp}f}"
            return f"${val:,.{dp}f}"
        if fmt == "percent":
            dp = int(dec_places) if isinstance(dec_places, int) and dec_places >= 0 else 1
            return f"{val * 100:.{dp}f}%"
        if fmt == "fixed2":
            return f"{val:,.2f}"
        if isinstance(dec_places, int) and dec_places >= 0:
            return f"{val:,.{dec_places}f}"
        if isinstance(val, float):
            if val.is_integer():
                return str(int(val))
            formatted = f"{val:.4f}".rstrip("0").rstrip(".")
            return "0" if formatted == "-0" else formatted
        return str(val)

    return str(val)


# =============================================================================
# Virtualized Formula Table Model
# =============================================================================


class FormulaTableModel(QAbstractTableModel):
    """QAbstractTableModel backed by ``FormulaEngine`` with Undo/Redo support."""

    sheetModified = Signal()
    validationFailed = Signal(str)

    MAX_UNDO = 100

    def __init__(
        self,
        engine: Optional[FormulaEngine] = None,
        rows: int = 200,
        cols: int = 26,
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self.engine: FormulaEngine = engine if engine is not None else FormulaEngine()
        self.charts = []
        self._rows: int = max(1, int(rows))
        self._cols: int = max(1, int(cols))
        self._undo_stack: List[Dict[str, Any]] = []
        self._redo_stack: List[Dict[str, Any]] = []
        self._is_dark: bool = False
        self._display_cache: Dict[Tuple[int, int], str] = {}
        self._brush_cache: Dict[str, QBrush] = {}
        self._font_cache: Dict[Tuple[bool, bool, bool], QFont] = {}
        self._font_point_size: Optional[float] = None
        if self.engine.raw_cells and not self.engine.computed_values:
            self.engine.recalculate_all()

    def set_font_point_size(self, pt: Optional[float]) -> None:
        self._font_point_size = float(pt) if pt is not None else None
        self._font_cache.clear()
        if self.engine.cell_styles:
            self._emit_dirty_coords(
                self.engine.cell_styles.keys(), [int(Qt.ItemDataRole.FontRole)]
            )

    def _get_brush(self, hex_str: str) -> QBrush:
        brush = self._brush_cache.get(hex_str)
        if brush is None:
            brush = QBrush(QColor(hex_str))
            self._brush_cache[hex_str] = brush
        return brush

    def _get_font(self, bold: bool, italic: bool, underline: bool) -> QFont:
        key = (bold, italic, underline)
        font = self._font_cache.get(key)
        if font is None:
            font = QFont()
            if self._font_point_size is not None:
                font.setPointSizeF(self._font_point_size)
            font.setBold(bold)
            font.setItalic(italic)
            font.setUnderline(underline)
            self._font_cache[key] = font
        return font

    def _invalidate_cache_coords(
        self, coords: Optional[Iterable[Tuple[int, int]]] = None
    ) -> None:
        if coords is None:
            self._display_cache.clear()
        else:
            for coord in coords:
                self._display_cache.pop(coord, None)

    def _emit_dirty_coords(
        self,
        coords: Iterable[Tuple[int, int]],
        roles: Optional[List[int]] = None,
    ) -> None:
        if self._rows <= 0 or self._cols <= 0:
            return
        min_r = self._rows
        max_r = -1
        min_c = self._cols
        max_c = -1
        for r, c in coords:
            if 0 <= r < self._rows and 0 <= c < self._cols:
                if r < min_r:
                    min_r = r
                if r > max_r:
                    max_r = r
                if c < min_c:
                    min_c = c
                if c > max_c:
                    max_c = c
        if max_r < min_r or max_c < min_c:
            return
        tl = self.index(min_r, min_c)
        br = self.index(max_r, max_c)
        if roles is None:
            self.dataChanged.emit(tl, br)
        else:
            self.dataChanged.emit(tl, br, roles)

    # --------------------------------------------------------- Qt Model API

    def rowCount(self, parent: QModelIndex = QModelIndex()) -> int:
        if parent.isValid():
            return 0
        return self._rows

    def columnCount(self, parent: QModelIndex = QModelIndex()) -> int:
        if parent.isValid():
            return 0
        return self._cols

    def headerData(
        self,
        section: int,
        orientation: Qt.Orientation,
        role: int = Qt.ItemDataRole.DisplayRole,
    ) -> Any:
        if role != Qt.ItemDataRole.DisplayRole:
            return None
        if orientation == Qt.Orientation.Horizontal:
            return col_index_to_letter(section)
        return str(section + 1)

    def flags(self, index: QModelIndex) -> Qt.ItemFlag:
        if not index.isValid():
            return Qt.ItemFlag.NoItemFlags
        return (
            Qt.ItemFlag.ItemIsEnabled
            | Qt.ItemFlag.ItemIsSelectable
            | Qt.ItemFlag.ItemIsEditable
        )

    def data(self, index: QModelIndex, role: int = Qt.ItemDataRole.DisplayRole) -> Any:
        if not index.isValid():
            return None
        r, c = index.row(), index.column()
        if r < 0 or c < 0 or r >= self._rows or c >= self._cols:
            return None

        style = self.engine.cell_styles.get((r, c))

        if role == Qt.ItemDataRole.EditRole:
            return self.engine.get_raw(r, c)

        if role == Qt.ItemDataRole.DisplayRole:
            cached = self._display_cache.get((r, c))
            if cached is not None:
                return cached
            val = self.engine.get_value(r, c)
            disp = format_cell_display(val, style)
            self._display_cache[(r, c)] = disp
            return disp

        if role == Qt.ItemDataRole.ToolTipRole:
            raw = self.engine.get_raw(r, c)
            if style and "number_range" in style:
                low, high = style["number_range"]
                return f"Allowed numbers: {low:g} to {high:g}, or blank"
            if isinstance(raw, str) and raw.startswith("="):
                val = self.engine.get_value(r, c)
                return f"{cell_to_ref(r, c)}: {raw} → {format_cell_display(val, style)}"
            return None

        if role == Qt.ItemDataRole.TextAlignmentRole:
            if not style:
                val = self.engine.get_value(r, c)
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    return int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                return int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            align = style.get("align")
            if align == "center":
                return int(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter)
            if align == "right":
                return int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            if align == "left":
                return int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            val = self.engine.get_value(r, c)
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                return int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            return int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

        if role == Qt.ItemDataRole.BackgroundRole:
            if not style:
                return None
            if "highlight_above" in style:
                number = self.engine.get_value(r, c)
                if type(number) in (int, float) and number > style["highlight_above"]:
                    return self._get_brush("#815115" if self._is_dark else "#ffe4a3")
            bg_hex = _normalize_hex_color(style.get("bg"))
            if bg_hex:
                return self._get_brush(bg_hex)
            return None

        if role == Qt.ItemDataRole.ForegroundRole:
            val = self.engine.get_value(r, c)
            if isinstance(val, str) and val in FormulaEngine._ALL_ERRORS:
                return self._get_brush("#f87171" if self._is_dark else "#dc2626")
            if not style:
                return None
            fg_hex = _normalize_hex_color(style.get("fg"))
            if fg_hex:
                return self._get_brush(fg_hex)
            return None

        if role == Qt.ItemDataRole.FontRole:
            if not style:
                return None
            bold = bool(style.get("bold", False))
            italic = bool(style.get("italic", False))
            underline = bool(style.get("underline", False))
            if bold or italic or underline:
                return self._get_font(bold, italic, underline)
            return None

        return None

    def setData(
        self,
        index: QModelIndex,
        value: Any,
        role: int = Qt.ItemDataRole.EditRole,
    ) -> bool:
        if role != Qt.ItemDataRole.EditRole or not index.isValid():
            return False
        r, c = index.row(), index.column()
        new_raw = str(value) if value is not None else ""
        old_raw = self.engine.get_raw(r, c)
        if new_raw == old_raw:
            return False

        error = invalid_entry(self.engine, {(r, c): new_raw})
        if error:
            self.validationFailed.emit(error)
            return False
        dirty = self.engine.set_cells_incremental({(r, c): new_raw})
        self._invalidate_cache_coords(dirty)
        self._push_undo_entry(
            {"kind": "delta", "raw": {(r, c): (old_raw, new_raw)}, "styles": {}}
        )
        self._emit_dirty_coords(dirty)
        self.sheetModified.emit()
        return True

    # --------------------------------------------------------- Undo / Redo

    def _snapshot(self) -> Dict[str, Any]:
        return {
            "charts": copy.deepcopy(self.charts),
            "raw": dict(self.engine.raw_cells),
            "styles": {k: dict(v) for k, v in self.engine.cell_styles.items()},
            "rows": self._rows,
            "cols": self._cols,
        }

    def _restore(self, snap: Dict[str, Any]) -> None:
        dim_changed = snap["rows"] != self._rows or snap["cols"] != self._cols
        if dim_changed:
            self.beginResetModel()
        self.charts[:] = copy.deepcopy(snap.get("charts", []))
        self.engine.raw_cells = dict(snap["raw"])
        self.engine.cell_styles = {k: dict(v) for k, v in snap["styles"].items()}
        self._rows = snap["rows"]
        self._cols = snap["cols"]
        self.engine.recalculate_all()
        self._display_cache.clear()
        if dim_changed:
            self.endResetModel()
        else:
            self._emit_all_data_changed()
        self.sheetModified.emit()

    def _push_undo_entry(self, entry: Dict[str, Any]) -> None:
        self._undo_stack.append(entry)
        if len(self._undo_stack) > self.MAX_UNDO:
            self._undo_stack.pop(0)
        self._redo_stack.clear()

    def _push_undo(self, snap_before: Dict[str, Any]) -> None:
        self._push_undo_entry(
            {"kind": "full", "before": snap_before, "after": self._snapshot()}
        )

    def _apply_delta(self, entry: Dict[str, Any], reverse: bool) -> None:
        raw_deltas: Dict[Tuple[int, int], Tuple[str, str]] = entry.get("raw", {})
        style_deltas: Dict[Tuple[int, int], Tuple[Dict[str, Any], Dict[str, Any]]] = entry.get(
            "styles", {}
        )
        dirty: Set[Tuple[int, int]] = set()
        if raw_deltas:
            updates = {
                coord: (old_v if reverse else new_v)
                for coord, (old_v, new_v) in raw_deltas.items()
            }
            dirty.update(self.engine.set_cells_incremental(updates))
        for coord, (old_st, new_st) in style_deltas.items():
            target_st = old_st if reverse else new_st
            if target_st:
                self.engine.cell_styles[coord] = dict(target_st)
            else:
                self.engine.cell_styles.pop(coord, None)
            dirty.add(coord)
        self._invalidate_cache_coords(dirty)
        self._emit_dirty_coords(dirty)
        self.sheetModified.emit()

    def can_undo(self) -> bool:
        return bool(self._undo_stack)

    def can_redo(self) -> bool:
        return bool(self._redo_stack)

    def undo(self) -> bool:
        if not self._undo_stack:
            return False
        entry = self._undo_stack.pop()
        self._redo_stack.append(entry)
        if entry.get("kind") == "delta":
            self._apply_delta(entry, reverse=True)
        else:
            snap = entry["before"] if "before" in entry else entry
            self._restore(snap)
        return True

    def redo(self) -> bool:
        if not self._redo_stack:
            return False
        entry = self._redo_stack.pop()
        self._undo_stack.append(entry)
        if entry.get("kind") == "delta":
            self._apply_delta(entry, reverse=False)
        else:
            self._restore(entry["after"])
        return True

    # --------------------------------------------------------- Batch & Style Ops

    def _emit_all_data_changed(self) -> None:
        if self._rows > 0 and self._cols > 0:
            tl = self.index(0, 0)
            br = self.index(self._rows - 1, self._cols - 1)
            self.dataChanged.emit(tl, br)

    def ensure_dimensions(self, min_rows: int, min_cols: int) -> None:
        target_r = max(self._rows, int(min_rows))
        target_c = max(self._cols, int(min_cols))
        if target_r == self._rows and target_c == self._cols:
            return
        self.beginResetModel()
        self._rows = target_r
        self._cols = target_c
        self.endResetModel()

    def reset_sheet(
        self,
        engine: Optional[FormulaEngine] = None,
        rows: int = 100,
        cols: int = 26,
    ) -> None:
        self.beginResetModel()
        self.engine = engine if engine is not None else FormulaEngine()
        self._rows = max(1, int(rows))
        self._cols = max(1, int(cols))
        self._undo_stack.clear()
        self._redo_stack.clear()
        self._display_cache.clear()
        if self.engine.raw_cells:
            self.engine.recalculate_all()
        self.endResetModel()

    def swap_worksheet(
        self,
        engine: FormulaEngine,
        rows: int,
        cols: int,
        undo_stack: List[Dict[str, Any]],
        redo_stack: List[Dict[str, Any]],
    ) -> None:
        """Swap the active worksheet engine and undo/redo buffers without clearing them."""
        self.beginResetModel()
        self.engine = engine
        self._rows = max(1, int(rows))
        self._cols = max(1, int(cols))
        self._undo_stack = undo_stack
        self._redo_stack = redo_stack
        self._display_cache.clear()
        if self.engine.raw_cells and not self.engine.computed_values:
            self.engine.recalculate_all()
        self.endResetModel()

    def set_cells_batch(self, updates: Dict[Tuple[int, int], str]) -> int:
        if not updates:
            return 0
        actual_updates: Dict[Tuple[int, int], str] = {}
        for (r, c), v in updates.items():
            new_raw = str(v) if v is not None else ""
            if self.engine.get_raw(r, c) != new_raw:
                actual_updates[(r, c)] = new_raw
        if not actual_updates:
            return 0

        error = invalid_entry(self.engine, actual_updates)
        if error:
            self.validationFailed.emit(error)
            return 0
        max_r = max(r for r, _ in actual_updates)
        max_c = max(c for _, c in actual_updates)
        dim_changed = (max_r + 1 > self._rows) or (max_c + 1 > self._cols)

        if dim_changed:
            snap_before = self._snapshot()
            self.beginResetModel()
            self._rows = max(self._rows, max_r + 1)
            self._cols = max(self._cols, max_c + 1)
            for (r, c), new_raw in actual_updates.items():
                self.engine.set_cell(r, c, new_raw)
            self.engine.recalculate_all()
            self._invalidate_cache_coords(None)
            self.endResetModel()
            self._push_undo(snap_before)
            self.sheetModified.emit()
            return len(actual_updates)

        raw_deltas = {
            coord: (self.engine.get_raw(*coord), new_raw)
            for coord, new_raw in actual_updates.items()
        }
        dirty = self.engine.set_cells_incremental(actual_updates)
        self._invalidate_cache_coords(dirty)
        self._push_undo_entry({"kind": "delta", "raw": raw_deltas, "styles": {}})
        self._emit_dirty_coords(dirty)
        self.sheetModified.emit()
        return len(actual_updates)

    def apply_style_to_cells(
        self,
        coords: List[Tuple[int, int]],
        key: str,
        value: Any,
        toggle: bool = False,
    ) -> None:
        if not coords:
            return
        if toggle:
            first_val = bool(self.engine.cell_styles.get(coords[0], {}).get(key, False))
            eff_val = not first_val
        else:
            eff_val = value

        style_deltas: Dict[Tuple[int, int], Tuple[Dict[str, Any], Dict[str, Any]]] = {}
        for r, c in coords:
            if (r, c) in style_deltas:
                continue
            old_st = dict(self.engine.cell_styles.get((r, c), {}))
            new_st = dict(old_st)
            if eff_val is None or (toggle and not eff_val):
                new_st.pop(key, None)
            else:
                new_st[key] = eff_val
            if new_st != old_st:
                style_deltas[(r, c)] = (old_st, new_st)
                if new_st:
                    self.engine.cell_styles[(r, c)] = new_st
                else:
                    self.engine.cell_styles.pop((r, c), None)

        if not style_deltas:
            return
        self._invalidate_cache_coords(style_deltas.keys())
        self._push_undo_entry({"kind": "delta", "raw": {}, "styles": style_deltas})
        self._emit_dirty_coords(
            style_deltas.keys(),
            [
                Qt.ItemDataRole.DisplayRole,
                Qt.ItemDataRole.BackgroundRole,
                Qt.ItemDataRole.ForegroundRole,
                Qt.ItemDataRole.FontRole,
                Qt.ItemDataRole.TextAlignmentRole,
            ],
        )
        self.sheetModified.emit()

    def adjust_decimals(self, coords: List[Tuple[int, int]], delta: int) -> None:
        """Increment or decrement ``decimal_places`` in [0, 8] for *coords*."""
        if not coords:
            return
        style_deltas: Dict[Tuple[int, int], Tuple[Dict[str, Any], Dict[str, Any]]] = {}
        for r, c in coords:
            if (r, c) in style_deltas:
                continue
            old_st = dict(self.engine.cell_styles.get((r, c), {}))
            new_st = dict(old_st)
            cur_dp = new_st.get("decimal_places")
            fmt = new_st.get("format", "general")
            if isinstance(cur_dp, int) and cur_dp >= 0:
                base_dp = cur_dp
            elif fmt == "percent":
                base_dp = 1
            elif fmt in ("currency", "fixed2"):
                base_dp = 2
            else:
                base_dp = 2
            next_dp = max(0, min(8, base_dp + int(delta)))
            if fmt == "fixed2":
                new_st.pop("format", None)
            new_st["decimal_places"] = next_dp
            if new_st != old_st:
                style_deltas[(r, c)] = (old_st, new_st)
                self.engine.cell_styles[(r, c)] = new_st

        if not style_deltas:
            return
        self._invalidate_cache_coords(style_deltas.keys())
        self._push_undo_entry({"kind": "delta", "raw": {}, "styles": style_deltas})
        self._emit_dirty_coords(style_deltas.keys(), [Qt.ItemDataRole.DisplayRole])
        self.sheetModified.emit()

    def clear_styles(self, coords: List[Tuple[int, int]]) -> None:
        """Clear all formatting styles on *coords* with delta undo."""
        if not coords:
            return
        style_deltas: Dict[Tuple[int, int], Tuple[Dict[str, Any], Dict[str, Any]]] = {}
        for r, c in coords:
            if (r, c) in style_deltas:
                continue
            old_st = self.engine.cell_styles.get((r, c))
            if old_st:
                retained = {k: v for k, v in old_st.items() if k == "number_range"}
                if retained == old_st:
                    continue
                style_deltas[(r, c)] = (dict(old_st), retained)
                if retained:
                    self.engine.cell_styles[(r, c)] = retained
                else:
                    self.engine.cell_styles.pop((r, c), None)

        if not style_deltas:
            return
        self._invalidate_cache_coords(style_deltas.keys())
        self._push_undo_entry({"kind": "delta", "raw": {}, "styles": style_deltas})
        self._emit_dirty_coords(
            style_deltas.keys(),
            [
                Qt.ItemDataRole.DisplayRole,
                Qt.ItemDataRole.BackgroundRole,
                Qt.ItemDataRole.ForegroundRole,
                Qt.ItemDataRole.FontRole,
                Qt.ItemDataRole.TextAlignmentRole,
            ],
        )
        self.sheetModified.emit()

    # --------------------------------------------------------- Structural Ops

    def structural_edit(self, axis: str, boundary: int, delta: int) -> None:
        """Insert (``delta > 0``) or delete (``delta < 0``) rows/cols at *boundary*."""
        if delta == 0:
            return
        if axis == "row" and delta < 0 and self._rows + delta < 1:
            return
        if axis == "col" and delta < 0 and self._cols + delta < 1:
            return

        snap_before = self._snapshot()
        old_raw = dict(self.engine.raw_cells)
        old_styles = {k: dict(v) for k, v in self.engine.cell_styles.items()}
        del_end = boundary + (-delta) - 1 if delta < 0 else None

        def _map_coord(coord: Tuple[int, int]) -> Optional[Tuple[int, int]]:
            r, c = coord
            v = r if axis == "row" else c
            if delta < 0:
                if boundary <= v <= del_end:
                    return None
                nv = v + delta if v > del_end else v
            else:
                nv = v + delta if v >= boundary else v
            return (nv, c) if axis == "row" else (r, nv)

        new_cells: Dict[Tuple[int, int], str] = {}
        for coord, val in old_raw.items():
            nc = _map_coord(coord)
            if nc is None:
                continue
            if isinstance(val, str) and val.startswith("="):
                val = _adjust_formula_for_structural_edit(val, axis, boundary, delta)
            new_cells[nc] = val

        new_styles: Dict[Tuple[int, int], Dict[str, Any]] = {}
        for coord, st in old_styles.items():
            nc = _map_coord(coord)
            if nc is not None:
                new_styles[nc] = dict(st)

        adjusted = []
        for chart in self.charts:
            first, last = chart["bounds"]
            start, end = _map_coord(first), _map_coord(last)
            if end is None and start:
                # A deletion intersecting the trailing edge shortens the data range.
                end = (boundary - 1, last[1]) if axis == "row" else (last[0], boundary - 1)
            if not start or not end or end[0] - start[0] < 2 or end[1] <= start[1]:
                continue
            adjusted.append({**chart, "bounds": [start, end]})
        self.charts[:] = adjusted
        self.beginResetModel()
        self.engine.raw_cells = new_cells
        self.engine.cell_styles = new_styles
        if axis == "row":
            self._rows = max(1, self._rows + delta)
        else:
            self._cols = max(1, self._cols + delta)
        self.engine.recalculate_all()
        self._display_cache.clear()
        self.endResetModel()

        self._push_undo(snap_before)
        self.sheetModified.emit()

    def sort_by_column(
        self,
        active_col: int,
        ascending: bool = True,
        bounds: Optional[Tuple[Tuple[int, int], Tuple[int, int]]] = None,
        freeze_top_row: bool = False,
    ) -> bool:
        """Sort rows on *active_col* while preserving row integrity, styles, and undo history."""
        if bounds is not None and bounds[1][0] > bounds[0][0]:
            (sort_start_r, col_min), (sort_end_r, col_max) = bounds
            col_span = (col_min, col_max)
        else:
            populated = list(self.engine.raw_cells.keys())
            if not populated:
                return False
            sort_start_r = min(r for r, _ in populated)
            sort_end_r = max(r for r, _ in populated)
            col_span = (min(c for _, c in populated), max(c for _, c in populated))

        if sort_end_r <= sort_start_r:
            return False

        if not (col_span[0] <= active_col <= col_span[1]):
            col_span = (min(col_span[0], active_col), max(col_span[1], active_col))

        has_header = False
        if freeze_top_row and sort_start_r == 0:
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
            return False

        rows_data = []
        for r in range(first_data_r, sort_end_r + 1):
            val = self.engine.get_value(r, active_col)
            raw_map = {c: self.engine.get_raw(r, c) for c in range(col_span[0], col_span[1] + 1)}
            style_map = {
                c: dict(self.engine.cell_styles.get((r, c), {}))
                for c in range(col_span[0], col_span[1] + 1)
            }
            rows_data.append((r, val, raw_map, style_map))

        def _sort_key(item):
            v = item[1]
            if isinstance(v, bool):
                return (1, 0.0, "true" if v else "false")
            if isinstance(v, (int, float)):
                return (0, float(v), "")
            if isinstance(v, str):
                s = v.strip().replace("$", "").replace(",", "")
                if s.endswith("%"):
                    try:
                        return (0, float(s[:-1].strip()) / 100.0, "")
                    except ValueError:
                        pass
                try:
                    return (0, float(s), "")
                except ValueError:
                    pass
            return (1, 0.0, str(v).lower())

        non_blank = [it for it in rows_data if it[1] is not None and it[1] != ""]
        blank_rows = [it for it in rows_data if it[1] is None or it[1] == ""]
        rows_sorted = sorted(non_blank, key=_sort_key, reverse=not ascending) + blank_rows

        if all(orig_r == first_data_r + idx for idx, (orig_r, _, _, _) in enumerate(rows_sorted)):
            return False

        snap_before = self._snapshot()
        new_cells = dict(self.engine.raw_cells)
        new_styles = {k: dict(v) for k, v in self.engine.cell_styles.items()}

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
                if style_map.get(c):
                    new_styles[(target_r, c)] = dict(style_map[c])
                else:
                    new_styles.pop((target_r, c), None)

        self.engine.raw_cells = new_cells
        self.engine.cell_styles = new_styles
        self.engine.recalculate_all()
        self._display_cache.clear()
        self._push_undo(snap_before)
        self._emit_all_data_changed()
        self.sheetModified.emit()
        return True


# =============================================================================
# AI Spreadsheet Patch Confirmation Dialog
# =============================================================================


class _SpreadsheetDiffQtDialog(QDialog):
    """Qt preview & confirmation dialog before applying AI cell patches."""

    def __init__(
        self,
        parent: Optional[QWidget],
        engine: FormulaEngine,
        patches: Dict[str, str],
        dark: bool = False,
        sheet_resolver: Optional[Callable[[str], Optional[FormulaEngine]]] = None,
    ):
        super().__init__(parent)
        self.setWindowTitle("Preview AI Spreadsheet Changes")
        self.setMinimumSize(680, 440)
        self.resize(740, 480)
        self._engine = engine
        self._patches = patches
        self._dark = bool(dark)
        self._sheet_resolver = sheet_resolver
        self._rows_meta: List[Tuple[str, str, str]] = []
        self._selected: Dict[str, str] = {}

        self._setup_ui()

    def _resolve_target_engine(self, coord_str: str) -> Tuple[Optional[FormulaEngine], str]:
        sheet_name, inner_coord = SpreadsheetPatchParser.split_sheet_qualified_ref(coord_str)
        if sheet_name is not None:
            eng = self._sheet_resolver(sheet_name) if self._sheet_resolver is not None else None
            return eng, inner_coord
        return self._engine, inner_coord

    def _setup_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setSpacing(8)

        new_count = 0
        overwrite_count = 0
        for coord_str in self._patches:
            target_eng, inner_coord = self._resolve_target_engine(coord_str)
            pos = parse_cell_ref(inner_coord)
            old_raw = target_eng.get_raw(pos[0], pos[1]) if (target_eng is not None and pos) else ""
            if old_raw == "":
                new_count += 1
            else:
                overwrite_count += 1

        hdr = QHBoxLayout()
        hdr.addWidget(
            QLabel(
                f"Proposed {len(self._patches)} cell edit(s) "
                f"({new_count} new, {overwrite_count} overwrite(s)). Review and confirm:",
                self,
            )
        )
        hdr.addStretch(1)
        self.empty_only_cb = QCheckBox("Target empty cells only", self)
        self.empty_only_cb.toggled.connect(self._apply_empty_only_filter)
        hdr.addWidget(self.empty_only_cb)
        layout.addLayout(hdr)

        # Compute preview values on cloned temporary FormulaEngines linked to a preview resolver
        def _clone_engine(src: FormulaEngine) -> FormulaEngine:
            cloned = FormulaEngine()
            cloned.raw_cells = dict(src.raw_cells)
            cloned.cell_styles = {k: dict(v) for k, v in src.cell_styles.items()}
            return cloned

        preview_clones: Dict[int, FormulaEngine] = {
            id(self._engine): _clone_engine(self._engine)
        }
        for coord_str, val in self._patches.items():
            target_eng, inner_coord = self._resolve_target_engine(coord_str)
            if target_eng is None:
                continue
            p_eng = preview_clones.get(id(target_eng))
            if p_eng is None:
                p_eng = _clone_engine(target_eng)
                preview_clones[id(target_eng)] = p_eng
            pos = parse_cell_ref(inner_coord)
            if pos:
                p_eng.set_cell(pos[0], pos[1], val)

        preview_eval_stack: Set[Tuple[int, int, int]] = set()

        def _preview_resolver(name: str) -> Optional[FormulaEngine]:
            if self._sheet_resolver is None:
                return None
            orig = self._sheet_resolver(name)
            if orig is None:
                return None
            return preview_clones.get(id(orig), orig)

        for p_eng in preview_clones.values():
            p_eng.set_workbook_context(_preview_resolver, preview_eval_stack)
        for p_eng in preview_clones.values():
            p_eng.recalculate_all()

        def _sort_key(item: Tuple[str, str]) -> Tuple[str, int, int]:
            sheet_name, inner_coord = SpreadsheetPatchParser.split_sheet_qualified_ref(item[0])
            pos = parse_cell_ref(inner_coord)
            return (sheet_name or "", pos[0] if pos else 999999, pos[1] if pos else 999999)

        sorted_items = sorted(self._patches.items(), key=_sort_key)

        self.table = QTableWidget(len(sorted_items), 5, self)
        self.table.setHorizontalHeaderLabels(
            ["Apply", "Cell", "Current", "Proposed", "Computed Preview"]
        )
        self.table.verticalHeader().setVisible(False)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)

        for r_idx, (coord_str, new_val) in enumerate(sorted_items):
            target_eng, inner_coord = self._resolve_target_engine(coord_str)
            pos = parse_cell_ref(inner_coord)
            old_raw = target_eng.get_raw(pos[0], pos[1]) if (target_eng is not None and pos) else ""
            p_eng = preview_clones.get(id(target_eng)) if target_eng is not None else None
            comp_val = p_eng.get_value(pos[0], pos[1]) if (p_eng is not None and pos) else ""
            comp_str = format_cell_display(
                comp_val, p_eng.cell_styles.get(pos, {}) if (p_eng is not None and pos) else None
            )

            chk_item = QTableWidgetItem()
            chk_item.setFlags(Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled)
            chk_item.setCheckState(
                Qt.CheckState.Checked if old_raw != new_val else Qt.CheckState.Unchecked
            )
            self.table.setItem(r_idx, 0, chk_item)
            self.table.setItem(r_idx, 1, QTableWidgetItem(coord_str))
            self.table.setItem(r_idx, 2, QTableWidgetItem(old_raw))
            self.table.setItem(r_idx, 3, QTableWidgetItem(new_val))
            comp_item = QTableWidgetItem(comp_str)
            if isinstance(comp_val, str) and comp_val in FormulaEngine._ALL_ERRORS:
                comp_item.setForeground(QBrush(QColor("#f87171" if self._dark else "#dc2626")))
            self.table.setItem(r_idx, 4, comp_item)
            self._rows_meta.append((coord_str, old_raw, new_val))

        layout.addWidget(self.table, 1)

        btn_row = QHBoxLayout()
        sel_all_btn = QPushButton("Select All", self)
        sel_all_btn.clicked.connect(lambda: self._set_all_checked(True))
        btn_row.addWidget(sel_all_btn)

        clr_all_btn = QPushButton("Clear All", self)
        clr_all_btn.clicked.connect(lambda: self._set_all_checked(False))
        btn_row.addWidget(clr_all_btn)

        btn_row.addStretch(1)

        cancel_btn = QPushButton("Cancel", self)
        cancel_btn.clicked.connect(self.reject)
        btn_row.addWidget(cancel_btn)

        apply_btn = QPushButton("Apply Selected", self)
        apply_btn.setObjectName("PrimaryButton")
        apply_btn.setDefault(True)
        apply_btn.clicked.connect(self._accept_selected)
        btn_row.addWidget(apply_btn)

        layout.addLayout(btn_row)

    def _set_all_checked(self, checked: bool) -> None:
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        for r in range(self.table.rowCount()):
            item = self.table.item(r, 0)
            if item is not None:
                item.setCheckState(state)

    def _apply_empty_only_filter(self, only_empty: bool) -> None:
        for r, (_coord, old_raw, new_val) in enumerate(self._rows_meta):
            item = self.table.item(r, 0)
            if item is not None:
                should_check = (old_raw == "") if only_empty else (old_raw != new_val)
                item.setCheckState(Qt.CheckState.Checked if should_check else Qt.CheckState.Unchecked)

    def _accept_selected(self) -> None:
        chosen: Dict[str, str] = {}
        for r, (coord_str, _old_raw, new_val) in enumerate(self._rows_meta):
            item = self.table.item(r, 0)
            if item is not None and item.checkState() == Qt.CheckState.Checked:
                chosen[coord_str] = new_val
        self._selected = chosen
        self.accept()

    def selected_patches(self) -> Dict[str, str]:
        return dict(self._selected)


# =============================================================================
# Interactive TableView with Spreadsheet Keyboard Navigation
# =============================================================================


class _SpreadsheetTableView(QTableView):
    """QTableView supporting Enter/Tab/Ctrl-Arrow navigation, Delete clear, clipboard ops, and zoom."""

    deleteRequested = Signal()
    copyRequested = Signal()
    cutRequested = Signal()
    pasteRequested = Signal()
    zoomStepRequested = Signal(int)
    zoomResetRequested = Signal()

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self._shift_anchor: Optional[Tuple[int, int]] = None

    def _is_cell_populated(self, row: int, col: int) -> bool:
        model = self.model()
        if model is None:
            return False
        if isinstance(model, FormulaTableModel):
            raw = model.engine.raw_cells.get((row, col))
            return raw is not None and str(raw) != ""
        val = model.data(model.index(row, col), Qt.ItemDataRole.DisplayRole)
        return val is not None and str(val) != ""

    def _find_ctrl_arrow_target(self, r: int, c: int, dr: int, dc: int) -> Tuple[int, int]:
        model = self.model()
        if model is None:
            return (r, c)
        rows = model.rowCount()
        cols = model.columnCount()
        nr, nc = r + dr, c + dc
        if not (0 <= nr < rows and 0 <= nc < cols):
            return (r, c)
        cur_pop = self._is_cell_populated(r, c)
        nxt_pop = self._is_cell_populated(nr, nc)
        if cur_pop and nxt_pop:
            tr, tc = nr, nc
            while (
                0 <= tr + dr < rows
                and 0 <= tc + dc < cols
                and self._is_cell_populated(tr + dr, tc + dc)
            ):
                tr += dr
                tc += dc
            return (tr, tc)
        tr, tc = nr, nc
        while 0 <= tr < rows and 0 <= tc < cols:
            if self._is_cell_populated(tr, tc):
                return (tr, tc)
            tr += dr
            tc += dc
        if dr < 0:
            return (0, c)
        if dr > 0:
            return (rows - 1, c)
        if dc < 0:
            return (r, 0)
        return (r, cols - 1)

    def _find_ctrl_end_target(self) -> Tuple[int, int]:
        model = self.model()
        if model is None or model.rowCount() <= 0 or model.columnCount() <= 0:
            return (0, 0)
        if isinstance(model, FormulaTableModel):
            max_r = -1
            max_c = -1
            for (rr, cc), raw in model.engine.raw_cells.items():
                if raw is not None and str(raw) != "":
                    if rr > max_r:
                        max_r = rr
                    if cc > max_c:
                        max_c = cc
            if max_r < 0 or max_c < 0:
                return (0, 0)
            max_r = max(0, min(model.rowCount() - 1, max_r))
            max_c = max(0, min(model.columnCount() - 1, max_c))
            return (max_r, max_c)
        return (0, 0)

    def _jump_to_cell(self, target_r: int, target_c: int, extend_selection: bool) -> None:
        model = self.model()
        if model is None or model.rowCount() <= 0 or model.columnCount() <= 0:
            return
        target_r = max(0, min(model.rowCount() - 1, target_r))
        target_c = max(0, min(model.columnCount() - 1, target_c))
        nxt = model.index(target_r, target_c)
        sel_model = self.selectionModel()
        if sel_model is None:
            self.setCurrentIndex(nxt)
            self.scrollTo(nxt)
            return
        if extend_selection:
            if self._shift_anchor is None:
                cur = self.currentIndex()
                self._shift_anchor = (cur.row(), cur.column()) if cur.isValid() else (0, 0)
            ar = max(0, min(model.rowCount() - 1, self._shift_anchor[0]))
            ac = max(0, min(model.columnCount() - 1, self._shift_anchor[1]))
            tl = model.index(min(ar, target_r), min(ac, target_c))
            br = model.index(max(ar, target_r), max(ac, target_c))
            sel_model.select(
                QItemSelection(tl, br), QItemSelectionModel.SelectionFlag.ClearAndSelect
            )
            sel_model.setCurrentIndex(nxt, QItemSelectionModel.SelectionFlag.NoUpdate)
        else:
            self._shift_anchor = (target_r, target_c)
            sel_model.select(
                QItemSelection(nxt, nxt), QItemSelectionModel.SelectionFlag.ClearAndSelect
            )
            sel_model.setCurrentIndex(nxt, QItemSelectionModel.SelectionFlag.NoUpdate)
        self.scrollTo(nxt)

    def mousePressEvent(self, event) -> None:
        super().mousePressEvent(event)
        if not (event.modifiers() & Qt.KeyboardModifier.ShiftModifier):
            cur = self.currentIndex()
            self._shift_anchor = (cur.row(), cur.column()) if cur.isValid() else None

    def keyPressEvent(self, event) -> None:
        key = event.key()
        mods = event.modifiers()

        if event.matches(QKeySequence.StandardKey.Copy):
            self.copyRequested.emit()
            return
        if event.matches(QKeySequence.StandardKey.Cut):
            self.cutRequested.emit()
            return
        if event.matches(QKeySequence.StandardKey.Paste):
            self.pasteRequested.emit()
            return

        if key in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace) and self.state() != QAbstractItemView.State.EditingState:
            self.deleteRequested.emit()
            return

        if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            if self.state() == QAbstractItemView.State.EditingState:
                super().keyPressEvent(event)
            dr = -1 if (mods & Qt.KeyboardModifier.ShiftModifier) else 1
            self._move_current(dr, 0)
            return

        if key == Qt.Key.Key_Tab:
            if self.state() == QAbstractItemView.State.EditingState:
                super().keyPressEvent(event)
            self._move_current(0, 1)
            return

        if key == Qt.Key.Key_Backtab:
            if self.state() == QAbstractItemView.State.EditingState:
                super().keyPressEvent(event)
            self._move_current(0, -1)
            return

        if self.state() != QAbstractItemView.State.EditingState:
            ctrl = bool(mods & Qt.KeyboardModifier.ControlModifier)
            shift = bool(mods & Qt.KeyboardModifier.ShiftModifier)
            alt = bool(mods & Qt.KeyboardModifier.AltModifier)
            if ctrl and not alt:
                arrow_dirs = {
                    Qt.Key.Key_Up: (-1, 0),
                    Qt.Key.Key_Down: (1, 0),
                    Qt.Key.Key_Left: (0, -1),
                    Qt.Key.Key_Right: (0, 1),
                }
                if key in arrow_dirs:
                    cur = self.currentIndex()
                    r = cur.row() if cur.isValid() else 0
                    c = cur.column() if cur.isValid() else 0
                    dr, dc = arrow_dirs[key]
                    tr, tc = self._find_ctrl_arrow_target(r, c, dr, dc)
                    self._jump_to_cell(tr, tc, extend_selection=shift)
                    event.accept()
                    return
                if key == Qt.Key.Key_Home:
                    self._jump_to_cell(0, 0, extend_selection=shift)
                    event.accept()
                    return
                if key == Qt.Key.Key_End:
                    tr, tc = self._find_ctrl_end_target()
                    self._jump_to_cell(tr, tc, extend_selection=shift)
                    event.accept()
                    return
                if key in (Qt.Key.Key_Plus, Qt.Key.Key_Equal):
                    self.zoomStepRequested.emit(10)
                    event.accept()
                    return
                if key == Qt.Key.Key_Minus and not shift:
                    self.zoomStepRequested.emit(-10)
                    event.accept()
                    return
                if key == Qt.Key.Key_0 and not shift:
                    self.zoomResetRequested.emit()
                    event.accept()
                    return
            if not ctrl and not shift and key in (
                Qt.Key.Key_Up,
                Qt.Key.Key_Down,
                Qt.Key.Key_Left,
                Qt.Key.Key_Right,
                Qt.Key.Key_Home,
                Qt.Key.Key_End,
                Qt.Key.Key_PageUp,
                Qt.Key.Key_PageDown,
            ):
                super().keyPressEvent(event)
                self._shift_anchor = None
                return

        super().keyPressEvent(event)

    def wheelEvent(self, event) -> None:
        if event.modifiers() & Qt.KeyboardModifier.ControlModifier:
            dy = event.angleDelta().y()
            if dy == 0:
                dy = event.pixelDelta().y()
            if dy != 0:
                self.zoomStepRequested.emit(10 if dy > 0 else -10)
            event.accept()
            return
        super().wheelEvent(event)

    def _move_current(self, dr: int, dc: int) -> None:
        model = self.model()
        if model is None:
            return
        cur = self.currentIndex()
        r = cur.row() if cur.isValid() else 0
        c = cur.column() if cur.isValid() else 0
        nr = max(0, min(model.rowCount() - 1, r + dr))
        nc = max(0, min(model.columnCount() - 1, c + dc))
        nxt = model.index(nr, nc)
        self.setCurrentIndex(nxt)
        self.scrollTo(nxt)


# =============================================================================
# Qt Spreadsheet Tab Widget
# =============================================================================


@dataclass
class _WorksheetState:
    name: str
    engine: FormulaEngine
    meta: Dict[str, Any] = field(default_factory=dict)
    rows: int = 200
    cols: int = 26
    undo_stack: List[Dict[str, Any]] = field(default_factory=list)
    redo_stack: List[Dict[str, Any]] = field(default_factory=list)
    last_cursor: Tuple[int, int] = (0, 0)


class QtSpreadsheetTab(QWidget):
    """Standalone PySide6 spreadsheet editor tab backed by ``FormulaEngine``."""

    modifiedChanged = Signal(bool)
    selectionInfoChanged = Signal(str)
    selectionStateChanged = Signal(dict)
    aiReferSelectionRequested = Signal(str, str)
    activeSheetChanged = Signal(str)
    zoomChanged = Signal(int)

    DEFAULT_COL_WIDTH = 92
    DEFAULT_ROW_HEIGHT = 24
    MIN_ZOOM = 50
    MAX_ZOOM = 200

    _FORMULA_TEMPLATES: Dict[str, str] = {
        "IF": '=IF(A1>0, "Yes", "No")',
        "IFERROR": "=IFERROR(A1/B1, 0)",
        "VLOOKUP": "=VLOOKUP(A2, A2:D10, 2, FALSE)",
        "XLOOKUP": '=XLOOKUP(A2, A2:A10, B2:B10, "")',
        "SUMIF": '=SUMIF(A2:A10, ">0", B2:B10)',
        "COUNTIF": '=COUNTIF(A2:A10, ">0")',
        "ROUND": "=ROUND(A1, 2)",
    }

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.file_path: Optional[str] = None
        self.meta: Dict[str, Any] = {}
        self._modified: bool = False
        self._protected_paths = set()
        self._is_dark: bool = False
        self._accent: Optional[str] = None
        self._theme_applied: bool = False
        self._cached_ai_ctx_chars: Optional[int] = None
        self._separators: List[QLabel] = []
        self._clipboard_origin: Optional[Tuple[int, int]] = None
        self._clipboard_text: str = ""
        self._clipboard_is_cut: bool = False
        self._zoom_pct: int = 100
        self._base_font_pt: float = 9.5

        self._summary_timer = QTimer(self)
        self._summary_timer.setSingleShot(True)
        self._summary_timer.timeout.connect(self._continue_summary)
        self._summary = None
        self._sel_timer = QTimer(self)
        self._sel_timer.setSingleShot(True)
        self._sel_timer.setInterval(16)
        self._sel_timer.timeout.connect(self._flush_selection_info)

        self.model = FormulaTableModel(rows=200, cols=26, parent=self)
        self.model.charts = self.meta.setdefault("charts", [])
        self.model.sheetModified.connect(self._on_model_modified)
        self.model.validationFailed.connect(self._validation_failed)
        self.model.dataChanged.connect(self._on_model_data_changed)

        self._xsheet_eval_stack: Set[Tuple[int, int, int]] = set()
        self._sheets: List[_WorksheetState] = [
            _WorksheetState(
                name="Sheet1",
                engine=self.model.engine,
                meta=self.meta,
                rows=self.model.rowCount(),
                cols=self.model.columnCount(),
                undo_stack=self.model._undo_stack,
                redo_stack=self.model._redo_stack,
            )
        ]
        self._active_sheet_idx: int = 0
        self.meta["sheet_name"] = "Sheet1"
        self.model.engine.set_workbook_context(
            self._resolve_sheet_engine, self._xsheet_eval_stack
        )

        self._setup_ui()
        self._setup_shortcuts()
        self._select_initial_cell()

    @property
    def engine(self) -> FormulaEngine:
        return self.model.engine

    def is_modified(self) -> bool:
        return self._modified

    # ------------------------------------------------------------------ UI

    def _setup_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(4, 4, 4, 4)
        root.setSpacing(4)

        # ---- Top Formatting & Structure Toolbar ------------------------
        self.inline_toolbar_widget = QWidget(self)
        tb = QHBoxLayout(self.inline_toolbar_widget)
        tb.setContentsMargins(0, 0, 0, 0)
        tb.setSpacing(3)

        self.bold_btn = self._tb_btn("B", "Bold (toggle)", bold=True)
        self.bold_btn.clicked.connect(self.toggle_bold)
        tb.addWidget(self.bold_btn)

        self.italic_btn = self._tb_btn("I", "Italic (toggle)", italic=True)
        self.italic_btn.clicked.connect(self.toggle_italic)
        tb.addWidget(self.italic_btn)

        self._add_vsep(tb)

        for label, align in (("L", "left"), ("C", "center"), ("R", "right")):
            btn = self._tb_btn(label, f"Align {align}")
            btn.clicked.connect(lambda _c=False, a=align: self.set_alignment(a))
            tb.addWidget(btn)

        self._add_vsep(tb)

        fill_btn = self._tb_btn("Fill", "Cell background color")
        fill_btn.clicked.connect(self.pick_fill_color)
        tb.addWidget(fill_btn)

        fg_btn = self._tb_btn("Text", "Cell text color")
        fg_btn.clicked.connect(self.pick_text_color)
        tb.addWidget(fg_btn)

        self._add_vsep(tb)

        curr_btn = self._tb_btn("$", "Format as Currency ($)")
        curr_btn.clicked.connect(lambda: self.set_number_format("currency"))
        tb.addWidget(curr_btn)

        pct_btn = self._tb_btn("%", "Format as Percent (%)")
        pct_btn.clicked.connect(lambda: self.set_number_format("percent"))
        tb.addWidget(pct_btn)

        dec_btn = self._tb_btn(".00", "Format with 2 decimal places")
        dec_btn.clicked.connect(lambda: self.set_number_format("fixed2"))
        tb.addWidget(dec_btn)

        self._add_vsep(tb)

        add_row_btn = self._tb_btn("+ Row", "Insert row below active cell")
        add_row_btn.clicked.connect(self.insert_row_below)
        tb.addWidget(add_row_btn)

        del_row_btn = self._tb_btn("- Row", "Delete selected row(s)")
        del_row_btn.clicked.connect(self.delete_selected_rows)
        tb.addWidget(del_row_btn)

        add_col_btn = self._tb_btn("+ Col", "Insert column right of active cell")
        add_col_btn.clicked.connect(self.insert_col_right)
        tb.addWidget(add_col_btn)

        del_col_btn = self._tb_btn("- Col", "Delete selected column(s)")
        del_col_btn.clicked.connect(self.delete_selected_cols)
        tb.addWidget(del_col_btn)

        self._add_vsep(tb)

        sort_az_btn = self._tb_btn("Sort A-Z", "Sort rows ascending by active column")
        sort_az_btn.clicked.connect(lambda: self.sort_active_column(ascending=True))
        tb.addWidget(sort_az_btn)

        sort_za_btn = self._tb_btn("Sort Z-A", "Sort rows descending by active column")
        sort_za_btn.clicked.connect(lambda: self.sort_active_column(ascending=False))
        tb.addWidget(sort_za_btn)

        self._add_vsep(tb)

        copy_md_btn = self._tb_btn("Copy Markdown Table", "Copy sheet as a Markdown table")
        copy_md_btn.clicked.connect(self.copy_markdown_table)
        tb.addWidget(copy_md_btn)

        tb.addStretch(1)
        root.addWidget(self.inline_toolbar_widget)

        # ---- Formula Bar -----------------------------------------------
        fx_row = QHBoxLayout()
        fx_row.setSpacing(6)

        self.cell_ref_label = QLabel("A1", self)
        self.cell_ref_label.setMinimumWidth(54)
        self.cell_ref_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        fx_row.addWidget(self.cell_ref_label)

        self._fx_badge = QLabel("fx", self)
        fx_row.addWidget(self._fx_badge)

        self.formula_edit = QLineEdit(self)
        self.formula_edit.setPlaceholderText("Enter value or formula (e.g. =SUM(A1:A10))")
        self.formula_edit.returnPressed.connect(self._commit_formula_bar)
        self.formula_edit.installEventFilter(self)
        fx_row.addWidget(self.formula_edit, 1)

        root.addLayout(fx_row)

        # ---- Inline Find Bar (Ctrl+F) ----------------------------------
        self.find_bar = QWidget(self)
        find_layout = QHBoxLayout(self.find_bar)
        find_layout.setContentsMargins(0, 2, 0, 2)
        find_layout.setSpacing(6)

        self._find_label = QLabel("Find:", self.find_bar)
        find_layout.addWidget(self._find_label)

        self.find_input = QLineEdit(self.find_bar)
        self.find_input.setPlaceholderText("Find value or formula...")
        self.find_input.returnPressed.connect(self._find_next)
        self.find_input.installEventFilter(self)
        find_layout.addWidget(self.find_input, 1)

        self.find_next_btn = QPushButton("Find Next", self.find_bar)
        self.find_next_btn.clicked.connect(self._find_next)
        find_layout.addWidget(self.find_next_btn)

        self.find_status_label = QLabel("", self.find_bar)
        find_layout.addWidget(self.find_status_label)

        self.find_close_btn = QToolButton(self.find_bar)
        self.find_close_btn.setText("×")
        self.find_close_btn.setToolTip("Close Find Bar (Esc)")
        self.find_close_btn.setAutoRaise(True)
        self.find_close_btn.clicked.connect(self.hide_find_bar)
        find_layout.addWidget(self.find_close_btn)

        self.find_bar.setVisible(False)
        esc_sc = QShortcut(QKeySequence(Qt.Key.Key_Escape), self.find_bar)
        esc_sc.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
        esc_sc.activated.connect(self.hide_find_bar)
        root.addWidget(self.find_bar)

        # ---- Main QTableView Grid --------------------------------------
        self.table_view = _SpreadsheetTableView(self)
        self.table_view.setModel(self.model)
        self.table_view.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.table_view.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        self.table_view.setAlternatingRowColors(False)
        self.table_view.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.table_view.setHorizontalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        h_hdr = self.table_view.horizontalHeader()
        v_hdr = self.table_view.verticalHeader()
        h_hdr.setDefaultSectionSize(self.DEFAULT_COL_WIDTH)
        v_hdr.setDefaultSectionSize(self.DEFAULT_ROW_HEIGHT)
        h_hdr.setSectionsClickable(True)
        v_hdr.setSectionsClickable(True)

        self.table_view.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table_view.customContextMenuRequested.connect(self._show_grid_context_menu)
        h_hdr.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        h_hdr.customContextMenuRequested.connect(self._show_col_header_context_menu)
        v_hdr.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        v_hdr.customContextMenuRequested.connect(self._show_row_header_context_menu)

        sel_model = self.table_view.selectionModel()
        if sel_model is not None:
            sel_model.currentChanged.connect(self._on_selection_changed)
            sel_model.selectionChanged.connect(lambda _s, _d: self._emit_selection_info())

        self.table_view.deleteRequested.connect(self._clear_selected_cells)
        self.table_view.copyRequested.connect(self._copy_selection)
        self.table_view.cutRequested.connect(self._cut_selection)
        self.table_view.pasteRequested.connect(self._paste_clipboard)
        pt = self.table_view.font().pointSizeF()
        self._base_font_pt = float(pt) if pt and pt > 0 else 9.5
        self.table_view.zoomStepRequested.connect(self.step_zoom)
        self.table_view.zoomResetRequested.connect(lambda: self.set_zoom(100))

        root.addWidget(self.table_view, 1)

        # ---- Bottom Worksheet Tab Bar ----------------------------------
        self.sheet_bar_widget = QWidget(self)
        self.sheet_bar_widget.setFixedHeight(28)
        sheet_bar_layout = QHBoxLayout(self.sheet_bar_widget)
        sheet_bar_layout.setContentsMargins(2, 2, 6, 2)
        sheet_bar_layout.setSpacing(4)

        self.add_sheet_btn = QToolButton(self.sheet_bar_widget)
        self.add_sheet_btn.setText("+")
        self.add_sheet_btn.setToolTip("Insert new worksheet")
        self.add_sheet_btn.setAutoRaise(True)
        self.add_sheet_btn.setFixedSize(22, 22)
        self.add_sheet_btn.clicked.connect(lambda: self.add_sheet())
        sheet_bar_layout.addWidget(self.add_sheet_btn)

        self.sheet_tab_bar = QTabBar(self.sheet_bar_widget)
        self.sheet_tab_bar.setShape(QTabBar.Shape.RoundedSouth)
        self.sheet_tab_bar.setDrawBase(False)
        self.sheet_tab_bar.setExpanding(False)
        self.sheet_tab_bar.setMovable(True)
        self.sheet_tab_bar.setElideMode(Qt.TextElideMode.ElideRight)
        self.sheet_tab_bar.setUsesScrollButtons(True)
        self.sheet_tab_bar.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.sheet_tab_bar.currentChanged.connect(self.switch_to_sheet)
        self.sheet_tab_bar.tabMoved.connect(self._on_sheet_tab_moved)
        self.sheet_tab_bar.tabBarDoubleClicked.connect(self._prompt_rename_sheet)
        self.sheet_tab_bar.customContextMenuRequested.connect(self._show_sheet_tab_context_menu)
        sheet_bar_layout.addWidget(self.sheet_tab_bar, 1)

        self._sheet_count_label = QLabel("1 sheet", self.sheet_bar_widget)
        sheet_bar_layout.addWidget(self._sheet_count_label)

        self._rebuild_sheet_tab_bar()
        root.addWidget(self.sheet_bar_widget)

        self.apply_theme(self._is_dark, force=True)

    def set_inline_toolbar_visible(self, visible: bool) -> None:
        """Show or hide the inline spreadsheet toolbar."""
        self.inline_toolbar_widget.setVisible(bool(visible))

    def zoom_pct(self) -> int:
        """Return the current grid zoom percentage (50-200)."""
        return self._zoom_pct

    def step_zoom(self, delta: int) -> None:
        """Adjust grid zoom percentage by ``delta``."""
        self.set_zoom(self._zoom_pct + int(delta))

    def set_zoom(self, pct: int, force: bool = False) -> None:
        """Set grid zoom percentage clamped to [MIN_ZOOM, MAX_ZOOM] and rescale fonts/headers."""
        clamped = max(self.MIN_ZOOM, min(self.MAX_ZOOM, int(pct)))
        if not force and clamped == self._zoom_pct:
            return
        self._snapshot_current_sheet_state()
        self._zoom_pct = clamped
        factor = clamped / 100.0
        scaled_pt = max(5.5, round(self._base_font_pt * factor, 1))

        view_font = self.table_view.font()
        view_font.setPointSizeF(scaled_pt)
        self.table_view.setFont(view_font)

        hdr_pt = max(5.5, round(self._base_font_pt * 0.92 * factor, 1))
        for hdr in (self.table_view.horizontalHeader(), self.table_view.verticalHeader()):
            hf = hdr.font()
            hf.setPointSizeF(hdr_pt)
            hdr.setFont(hf)

        self.model.set_font_point_size(scaled_pt if clamped != 100 else None)
        self._apply_sheet_header_sizes(self.meta)
        self.table_view.viewport().update()
        self.zoomChanged.emit(clamped)

    def _tb_btn(
        self,
        text: str,
        tooltip: str,
        bold: bool = False,
        italic: bool = False,
    ) -> QToolButton:
        btn = QToolButton(self)
        btn.setText(text)
        btn.setToolTip(tooltip)
        btn.setAutoRaise(True)
        if bold or italic:
            f = btn.font()
            f.setBold(bold)
            f.setItalic(italic)
            btn.setFont(f)
        return btn

    def apply_theme(self, dark: bool, accent: Optional[str] = None, force: bool = False) -> None:
        """Apply light or dark theme styling to spreadsheet formula bar and separators."""
        norm_dark = bool(dark)
        norm_acc = (accent or "").strip() or None
        if self._theme_applied and not force and norm_dark == self._is_dark and norm_acc == self._accent:
            return
        self._theme_applied = True
        self._is_dark = norm_dark
        self.model._is_dark = self._is_dark
        self._accent = norm_acc
        acc = self._accent
        if self._is_dark:
            ref_border = acc or "#334155"
            ref_fg = (
                acc
                if (acc and QColor(acc).isValid() and QColor(acc).lightness() >= 110)
                else "#e2e8f0"
            )
            self.cell_ref_label.setStyleSheet(
                f"QLabel {{ border: 1px solid {ref_border}; border-radius: 3px; padding: 2px 6px; "
                f"font-weight: bold; background: #1e293b; color: {ref_fg}; }}"
            )
            self._fx_badge.setStyleSheet("color: #94a3b8; font-style: italic; font-weight: bold;")
            sep_style = "color: #475569; padding: 0px 2px;"
        else:
            ref_border = acc or "#cbd5e1"
            ref_fg = (
                acc
                if (acc and QColor(acc).isValid() and QColor(acc).lightness() <= 145)
                else "#0f172a"
            )
            self.cell_ref_label.setStyleSheet(
                f"QLabel {{ border: 1px solid {ref_border}; border-radius: 3px; padding: 2px 6px; "
                f"font-weight: bold; background: #f8fafc; color: {ref_fg}; }}"
            )
            self._fx_badge.setStyleSheet("color: #64748b; font-style: italic; font-weight: bold;")
            sep_style = "color: #cbd5e1; padding: 0px 2px;"
        self.formula_edit.setAccessibleName("Formula bar")
        self.cell_ref_label.setAccessibleName("Active cell")
        if acc:
            focus_css = f"QLineEdit:focus {{ border: 1px solid {acc}; }}"
            self.formula_edit.setStyleSheet(
                "QLineEdit { padding: 3px 8px; border-radius: 5px; }" + focus_css
            )
            self.find_input.setStyleSheet(focus_css)
        else:
            self.formula_edit.setStyleSheet("")
            self.find_input.setStyleSheet("")
        self.find_status_label.setStyleSheet(
            "color: #94a3b8;" if self._is_dark else "color: #64748b;"
        )
        for sep in self._separators:
            sep.setStyleSheet(sep_style)
        self._refresh_sheet_bar_theme()

    def _refresh_sheet_bar_theme(self) -> None:
        """Apply light/dark and accent styling to the bottom worksheet tab bar."""
        acc = self._accent
        has_valid_acc = bool(acc and QColor(acc).isValid())
        if self._is_dark:
            tab_acc = acc if has_valid_acc else "#3b82f6"
            self.sheet_bar_widget.setStyleSheet(
                "QWidget { background: #0f172a; border-top: 1px solid #334155; }"
            )
            self.add_sheet_btn.setStyleSheet(
                "QToolButton { color: #cbd5e1; background: transparent; border: 1px solid transparent; "
                "border-radius: 3px; font-weight: bold; } "
                "QToolButton:hover { background: #1e293b; border-color: #334155; color: #f8fafc; }"
            )
            self.sheet_tab_bar.setStyleSheet(
                "QTabBar { background: transparent; border: none; } "
                "QTabBar::tab { background: #1e293b; color: #94a3b8; border: 1px solid #334155; "
                "border-top: none; padding: 3px 10px; margin-right: 2px; "
                "border-bottom-left-radius: 4px; border-bottom-right-radius: 4px; } "
                "QTabBar::tab:hover { background: #334155; color: #e2e8f0; } "
                f"QTabBar::tab:selected {{ background: #0f172a; color: #f8fafc; font-weight: bold; "
                f"border: 1px solid {tab_acc}; border-bottom: 2px solid {tab_acc}; }}"
            )
            self._sheet_count_label.setStyleSheet(
                "color: #94a3b8; font-size: 11px; border: none; background: transparent;"
            )
        else:
            tab_acc = acc if has_valid_acc else "#2563eb"
            self.sheet_bar_widget.setStyleSheet(
                "QWidget { background: #f1f5f9; border-top: 1px solid #cbd5e1; }"
            )
            self.add_sheet_btn.setStyleSheet(
                "QToolButton { color: #475569; background: transparent; border: 1px solid transparent; "
                "border-radius: 3px; font-weight: bold; } "
                "QToolButton:hover { background: #e2e8f0; border-color: #cbd5e1; color: #0f172a; }"
            )
            self.sheet_tab_bar.setStyleSheet(
                "QTabBar { background: transparent; border: none; } "
                "QTabBar::tab { background: #e2e8f0; color: #475569; border: 1px solid #cbd5e1; "
                "border-top: none; padding: 3px 10px; margin-right: 2px; "
                "border-bottom-left-radius: 4px; border-bottom-right-radius: 4px; } "
                "QTabBar::tab:hover { background: #f8fafc; color: #0f172a; } "
                f"QTabBar::tab:selected {{ background: #ffffff; color: #0f172a; font-weight: bold; "
                f"border: 1px solid {tab_acc}; border-bottom: 2px solid {tab_acc}; }}"
            )
            self._sheet_count_label.setStyleSheet(
                "color: #64748b; font-size: 11px; border: none; background: transparent;"
            )

    # --------------------------------------------------------- Multi-Sheet Workbook

    def _resolve_sheet_engine(self, sheet_name: str) -> Optional[FormulaEngine]:
        """Resolve a worksheet name (case-insensitive) to its ``FormulaEngine``."""
        key = (sheet_name or "").strip().lower()
        if not key:
            return None
        for ws in self._sheets:
            if ws.name.strip().lower() == key:
                return ws.engine
        return None

    def _relink_all_sheets(self) -> None:
        """Attach the workbook cross-sheet resolver and eval stack to all worksheets."""
        for ws in self._sheets:
            ws.engine.set_workbook_context(self._resolve_sheet_engine, self._xsheet_eval_stack)

    def _rebuild_sheet_tab_bar(self) -> None:
        """Rebuild ``sheet_tab_bar`` tabs and update the sheet count label."""
        self.sheet_tab_bar.blockSignals(True)
        try:
            while self.sheet_tab_bar.count() > 0:
                self.sheet_tab_bar.removeTab(0)
            for ws in self._sheets:
                self.sheet_tab_bar.addTab(ws.name)
            if 0 <= self._active_sheet_idx < len(self._sheets):
                self.sheet_tab_bar.setCurrentIndex(self._active_sheet_idx)
        finally:
            self.sheet_tab_bar.blockSignals(False)
        cnt = len(self._sheets)
        self._sheet_count_label.setText(f"{cnt} sheet" if cnt == 1 else f"{cnt} sheets")

    def change_chart(self, index, spec):
        before = self.model._snapshot()
        if spec is None:
            self.model.charts.pop(index)
        elif index is None:
            self.model.charts.append(spec)
        else:
            self.model.charts[index].update(spec)
        self.model._push_undo(before)
        self.model.sheetModified.emit()

    def _snapshot_current_sheet_state(self) -> None:
        """Persist active model dimensions, cursor, and header sizes into ``_sheets``."""
        if not (0 <= self._active_sheet_idx < len(self._sheets)):
            return
        ws = self._sheets[self._active_sheet_idx]
        ws.engine = self.model.engine
        ws.rows = self.model.rowCount()
        ws.cols = self.model.columnCount()
        ws.undo_stack = self.model._undo_stack
        ws.redo_stack = self.model._redo_stack
        ws.meta = self.meta
        ws.meta["sheet_name"] = ws.name

        cur = self.table_view.currentIndex()
        if cur.isValid():
            ws.last_cursor = (cur.row(), cur.column())

        h_hdr = self.table_view.horizontalHeader()
        v_hdr = self.table_view.verticalHeader()
        factor = max(0.5, self._zoom_pct / 100.0)
        col_widths: Dict[int, int] = {}
        for c in range(ws.cols):
            w = h_hdr.sectionSize(c)
            if w != h_hdr.defaultSectionSize():
                col_widths[c] = max(12, int(round(w / factor)))
        row_heights: Dict[int, int] = {}
        for r in range(ws.rows):
            h = v_hdr.sectionSize(r)
            if h != v_hdr.defaultSectionSize():
                row_heights[r] = max(12, int(round(h / factor)))
        ws.meta["col_widths"] = col_widths
        ws.meta["row_heights"] = row_heights

    def _apply_sheet_header_sizes(self, meta: Dict[str, Any]) -> None:
        """Reset headers and apply saved column widths and row heights from ``meta``."""
        self._reset_header_sizes()
        h_hdr = self.table_view.horizontalHeader()
        v_hdr = self.table_view.verticalHeader()
        cols = self.model.columnCount()
        rows = self.model.rowCount()
        factor = max(0.5, self._zoom_pct / 100.0)
        self.table_view.setUpdatesEnabled(False)
        h_hdr.setUpdatesEnabled(False)
        v_hdr.setUpdatesEnabled(False)
        try:
            for c_idx, px in ((meta or {}).get("col_widths") or {}).items():
                try:
                    ci = int(c_idx)
                    if 0 <= ci < cols and int(px) > 10:
                        h_hdr.resizeSection(ci, max(20, int(round(int(px) * factor))))
                except (TypeError, ValueError):
                    pass
            for r_idx, px in ((meta or {}).get("row_heights") or {}).items():
                try:
                    ri = int(r_idx)
                    if 0 <= ri < rows and int(px) > 10:
                        v_hdr.resizeSection(ri, max(14, int(round(int(px) * factor))))
                except (TypeError, ValueError):
                    pass
        finally:
            v_hdr.setUpdatesEnabled(True)
            h_hdr.setUpdatesEnabled(True)
            self.table_view.setUpdatesEnabled(True)

    def _unique_sheet_name(self, base_name: Optional[str] = None) -> str:
        """Return a unique Excel-safe worksheet name (<= 31 chars)."""
        existing = {ws.name.strip().lower() for ws in self._sheets}
        if base_name is None:
            n = len(self._sheets) + 1
            while True:
                candidate = f"Sheet{n}"
                if candidate.lower() not in existing:
                    return candidate
                n += 1
        cleaned = re.sub(r"[:\\/?*\[\]]", "_", str(base_name)).strip()[:31]
        if not cleaned:
            cleaned = "Sheet"
        if cleaned.lower() not in existing:
            return cleaned
        n = 2
        while True:
            suffix = f" ({n})"
            candidate = f"{cleaned[: 31 - len(suffix)].rstrip()}{suffix}"
            if candidate.lower() not in existing:
                return candidate
            n += 1

    def sheet_names(self) -> List[str]:
        """Return worksheet names in tab order."""
        return [ws.name for ws in self._sheets]

    def active_sheet_name(self) -> str:
        """Return the currently active worksheet name."""
        if 0 <= self._active_sheet_idx < len(self._sheets):
            return self._sheets[self._active_sheet_idx].name
        return "Sheet1"

    def sheet_count(self) -> int:
        """Return the number of worksheets in the workbook."""
        return len(self._sheets)

    def switch_to_sheet(self, index: int) -> bool:
        """Switch the active table view to worksheet ``index``."""
        if not (0 <= index < len(self._sheets)) or index == self._active_sheet_idx:
            return False
        self._snapshot_current_sheet_state()
        self._active_sheet_idx = index
        target = self._sheets[index]
        self.meta = target.meta
        self._cached_ai_ctx_chars = None

        self.sheet_tab_bar.blockSignals(True)
        try:
            if self.sheet_tab_bar.currentIndex() != index:
                self.sheet_tab_bar.setCurrentIndex(index)
        finally:
            self.sheet_tab_bar.blockSignals(False)

        if target.engine.has_cross_sheet_formulas():
            self._xsheet_eval_stack.clear()
            target.engine.invalidate_cross_sheet_formulas()

        self.model.charts = self.meta.setdefault("charts", [])
        self.model.swap_worksheet(
            target.engine,
            target.rows,
            target.cols,
            target.undo_stack,
            target.redo_stack,
        )
        self._apply_sheet_header_sizes(target.meta)
        self._restore_current_cell(target.last_cursor[0], target.last_cursor[1])
        self._flush_selection_info()
        self.activeSheetChanged.emit(target.name)
        return True

    def add_sheet(self, name: Optional[str] = None, switch: bool = True) -> str:
        """Insert a new empty worksheet and optionally switch to it."""
        unique_name = self._unique_sheet_name(name)
        ws = _WorksheetState(
            name=unique_name,
            engine=FormulaEngine(),
            meta={"sheet_name": unique_name},
            rows=200,
            cols=26,
        )
        self._sheets.append(ws)
        self._relink_all_sheets()
        self._rebuild_sheet_tab_bar()
        self._cached_ai_ctx_chars = None
        if not self._modified:
            self._modified = True
            self.modifiedChanged.emit(True)
        if switch:
            self.switch_to_sheet(len(self._sheets) - 1)
        return unique_name

    def rename_sheet(self, index: int, new_name: str) -> bool:
        """Rename worksheet ``index`` after validating Excel sheet-name rules."""
        if not (0 <= index < len(self._sheets)):
            return False
        cleaned = (new_name or "").strip()
        if not cleaned or len(cleaned) > 31 or re.search(r"[:\\/?*\[\]]", cleaned):
            return False
        lowered = cleaned.lower()
        for i, ws in enumerate(self._sheets):
            if i != index and ws.name.strip().lower() == lowered:
                return False

        ws = self._sheets[index]
        if ws.name == cleaned:
            return True
        old = ws.name
        ws.name = cleaned

        def rewrite(value):
            return rename_sheet_refs(value, old, cleaned)

        self._snapshot_current_sheet_state()
        for sheet in self._sheets:
            # Undo must not resurrect the previous sheet name.
            for entry in sheet.undo_stack + sheet.redo_stack:
                if entry["kind"] == "delta":
                    for key, (before, after) in entry["raw"].items():
                        entry["raw"][key] = (rewrite(before), rewrite(after))
                else:
                    for snapshot in (entry["before"], entry["after"]):
                        snapshot["raw"] = {k: rewrite(v) for k, v in snapshot["raw"].items()}
            for coord, value in sheet.engine.raw_cells.items():
                sheet.engine.raw_cells[coord] = rewrite(value)
        for sheet in self._sheets:
            sheet.engine.recalculate_all()
        self.model._invalidate_cache_coords(None)
        self.model._emit_dirty_coords(set(self.engine.raw_cells))
        self._sync_formula_bar_from_current()
        ws.meta["sheet_name"] = cleaned
        self.sheet_tab_bar.setTabText(index, cleaned)
        self._cached_ai_ctx_chars = None
        if not self._modified:
            self._modified = True
            self.modifiedChanged.emit(True)
        if index == self._active_sheet_idx:
            self.activeSheetChanged.emit(cleaned)
        return True

    def _prompt_rename_sheet(self, index: int) -> None:
        if not (0 <= index < len(self._sheets)):
            return
        cur_name = self._sheets[index].name
        new_name, ok = QInputDialog.getText(
            self, "Rename Worksheet", "Worksheet name:", text=cur_name
        )
        if not ok:
            return
        if not self.rename_sheet(index, new_name):
            QMessageBox.warning(
                self,
                "Invalid Worksheet Name",
                "Worksheet names must be 1-31 characters, unique, and cannot contain : \\ / ? * [ ].",
            )

    def duplicate_sheet(self, index: int) -> str:
        """Duplicate worksheet ``index`` right after itself and switch to the copy."""
        if not (0 <= index < len(self._sheets)):
            return ""
        if index == self._active_sheet_idx:
            self._snapshot_current_sheet_state()
        src = self._sheets[index]
        existing = {ws.name.strip().lower() for ws in self._sheets}
        n = 2
        while True:
            suffix = f" ({n})"
            candidate = f"{src.name[: 31 - len(suffix)].rstrip()}{suffix}"
            if candidate.lower() not in existing:
                break
            n += 1

        new_eng = FormulaEngine()
        new_eng.raw_cells = dict(src.engine.raw_cells)
        new_eng.cell_styles = copy.deepcopy(src.engine.cell_styles)
        new_meta = copy.deepcopy(src.meta)
        new_meta["sheet_name"] = candidate
        new_ws = _WorksheetState(
            name=candidate,
            engine=new_eng,
            meta=new_meta,
            rows=src.rows,
            cols=src.cols,
            last_cursor=src.last_cursor,
        )
        insert_idx = index + 1
        self._sheets.insert(insert_idx, new_ws)
        if insert_idx <= self._active_sheet_idx:
            self._active_sheet_idx += 1
        self._relink_all_sheets()
        if new_eng.raw_cells:
            new_eng.recalculate_all()
        self._rebuild_sheet_tab_bar()
        self._cached_ai_ctx_chars = None
        if not self._modified:
            self._modified = True
            self.modifiedChanged.emit(True)
        self.switch_to_sheet(insert_idx)
        return candidate

    def delete_sheet(self, index: int) -> bool:
        """Delete worksheet ``index`` if more than one sheet exists."""
        if len(self._sheets) <= 1 or not (0 <= index < len(self._sheets)):
            return False
        if index == self._active_sheet_idx:
            target_idx = index if index < len(self._sheets) - 1 else index - 1
            self._sheets.pop(index)
            self._active_sheet_idx = target_idx
        else:
            self._snapshot_current_sheet_state()
            self._sheets.pop(index)
            if index < self._active_sheet_idx:
                self._active_sheet_idx -= 1

        self._relink_all_sheets()
        self._rebuild_sheet_tab_bar()

        active_ws = self._sheets[self._active_sheet_idx]
        self.meta = active_ws.meta
        self._cached_ai_ctx_chars = None
        if active_ws.engine.has_cross_sheet_formulas():
            self._xsheet_eval_stack.clear()
            active_ws.engine.invalidate_cross_sheet_formulas()

        self.model.charts = self.meta.setdefault("charts", [])
        self.model.swap_worksheet(
            active_ws.engine,
            active_ws.rows,
            active_ws.cols,
            active_ws.undo_stack,
            active_ws.redo_stack,
        )
        self._apply_sheet_header_sizes(active_ws.meta)
        self._restore_current_cell(active_ws.last_cursor[0], active_ws.last_cursor[1])
        self._flush_selection_info()
        if not self._modified:
            self._modified = True
            self.modifiedChanged.emit(True)
        self.activeSheetChanged.emit(active_ws.name)
        return True

    def _move_sheet(self, from_idx: int, to_idx: int) -> None:
        if (
            from_idx == to_idx
            or not (0 <= from_idx < len(self._sheets))
            or not (0 <= to_idx < len(self._sheets))
        ):
            return
        active_ws = self._sheets[self._active_sheet_idx]
        moved = self._sheets.pop(from_idx)
        self._sheets.insert(to_idx, moved)
        self._active_sheet_idx = self._sheets.index(active_ws)
        self._rebuild_sheet_tab_bar()
        self._cached_ai_ctx_chars = None
        if not self._modified:
            self._modified = True
            self.modifiedChanged.emit(True)

    def _on_sheet_tab_moved(self, from_idx: int, to_idx: int) -> None:
        if (
            from_idx == to_idx
            or not (0 <= from_idx < len(self._sheets))
            or not (0 <= to_idx < len(self._sheets))
        ):
            return
        active_ws = self._sheets[self._active_sheet_idx]
        moved = self._sheets.pop(from_idx)
        self._sheets.insert(to_idx, moved)
        self._active_sheet_idx = self._sheets.index(active_ws)
        self._cached_ai_ctx_chars = None
        if not self._modified:
            self._modified = True
            self.modifiedChanged.emit(True)

    def _show_sheet_tab_context_menu(self, pos) -> None:
        idx = self.sheet_tab_bar.tabAt(pos)
        if idx < 0:
            idx = self._active_sheet_idx
        menu = QMenu(self)
        menu.addAction("Rename Sheet...", lambda: self._prompt_rename_sheet(idx))
        menu.addAction("Duplicate Sheet", lambda: self.duplicate_sheet(idx))
        menu.addAction("Insert Sheet", lambda: self.add_sheet())
        move_left_act = menu.addAction("Move Left", lambda: self._move_sheet(idx, idx - 1))
        move_left_act.setEnabled(idx > 0)
        move_right_act = menu.addAction("Move Right", lambda: self._move_sheet(idx, idx + 1))
        move_right_act.setEnabled(idx < len(self._sheets) - 1)
        menu.addSeparator()
        del_act = menu.addAction("Delete Sheet", lambda: self.delete_sheet(idx))
        del_act.setEnabled(self.sheet_count() > 1)
        menu.exec(self.sheet_tab_bar.mapToGlobal(pos))

    def _add_vsep(self, layout: QHBoxLayout) -> None:
        sep = QLabel("|", self)
        sep.setStyleSheet("color: #cbd5e1; padding: 0px 2px;")
        self._separators.append(sep)
        layout.addWidget(sep)

    def _setup_shortcuts(self) -> None:
        pass

    def _select_initial_cell(self) -> None:
        idx = self.model.index(0, 0)
        self.table_view.setCurrentIndex(idx)
        self._sync_formula_bar_from_current()
        self._flush_selection_info()

    # --------------------------------------------------------- Selection & Formula Bar

    def eventFilter(self, obj, event) -> bool:
        if event.type() == QEvent.Type.KeyPress and event.key() == Qt.Key.Key_Escape:
            if obj is self.formula_edit:
                self._sync_formula_bar_from_current()
                self.table_view.setFocus()
                return True
            if obj is self.find_input:
                self.hide_find_bar()
                return True
        return super().eventFilter(obj, event)

    def show_find_bar(self) -> None:
        """Show and focus the inline Find Bar."""
        self.find_bar.setVisible(True)
        self.find_input.setFocus()
        self.find_input.selectAll()

    def hide_find_bar(self) -> None:
        """Hide the inline Find Bar and return focus to the table grid."""
        self.find_bar.setVisible(False)
        self.find_status_label.setText("")
        self.table_view.setFocus()

    def _find_next(self) -> None:
        """Jump to the next populated cell whose display value or raw formula matches query."""
        query = self.find_input.text().strip().lower()
        if not query:
            self.find_status_label.setText("")
            return

        matches: List[Tuple[int, int]] = []
        for r, c in sorted(self.engine.raw_cells.keys()):
            raw = self.engine.get_raw(r, c).lower()
            val = self.engine.get_value(r, c)
            st = self.engine.cell_styles.get((r, c), {})
            disp = format_cell_display(val, st).lower()
            if query in disp or query in raw:
                matches.append((r, c))

        if not matches:
            self.find_status_label.setText("No match")
            return

        cur = self.table_view.currentIndex()
        cur_pos = (cur.row(), cur.column()) if cur.isValid() else (-1, -1)
        target = next((coord for coord in matches if coord > cur_pos), None)
        wrapped = False
        if target is None:
            target = matches[0]
            wrapped = True

        self._restore_current_cell(target[0], target[1])
        self.table_view.scrollTo(self.model.index(target[0], target[1]))
        ref = cell_to_ref(target[0], target[1])
        self.find_status_label.setText(f"{ref} (wrapped)" if wrapped else ref)

    def _selected_coords(self, max_cells: int = 5000) -> List[Tuple[int, int]]:
        sel_model = self.table_view.selectionModel()
        if sel_model is not None:
            selection = sel_model.selection()
            if not selection.isEmpty():
                seen: Set[Tuple[int, int]] = set()
                coords: List[Tuple[int, int]] = []
                for rg in selection:
                    for r in range(rg.top(), rg.bottom() + 1):
                        for c in range(rg.left(), rg.right() + 1):
                            coord = (r, c)
                            if coord not in seen:
                                seen.add(coord)
                                coords.append(coord)
                                if len(coords) >= max_cells:
                                    coords.sort()
                                    return coords
                if coords:
                    coords.sort()
                    return coords
        cur = self.table_view.currentIndex()
        if cur.isValid():
            return [(cur.row(), cur.column())]
        return [(0, 0)]

    def _selected_bounds(self) -> Tuple[Tuple[int, int], Tuple[int, int]]:
        sel_model = self.table_view.selectionModel()
        if sel_model is not None:
            selection = sel_model.selection()
            if not selection.isEmpty():
                min_r = min(rg.top() for rg in selection)
                max_r = max(rg.bottom() for rg in selection)
                min_c = min(rg.left() for rg in selection)
                max_c = max(rg.right() for rg in selection)
                return (min_r, min_c), (max_r, max_c)
        cur = self.table_view.currentIndex()
        if cur.isValid():
            return (cur.row(), cur.column()), (cur.row(), cur.column())
        return (0, 0), (0, 0)

    def get_selection_info_dict(self) -> Dict[str, Any]:
        """Return structured metadata describing the current selection."""
        (min_r, min_c), (max_r, max_c) = self._selected_bounds()
        bounds = ((min_r, min_c), (max_r, max_c))
        row_cnt = self.model.rowCount()
        col_cnt = self.model.columnCount()
        all_selected = (
            min_r == 0
            and max_r >= row_cnt - 1
            and min_c == 0
            and max_c >= col_cnt - 1
        )
        col_selected = not all_selected and min_r == 0 and max_r >= row_cnt - 1
        row_selected = not all_selected and min_c == 0 and max_c >= col_cnt - 1

        if all_selected:
            kind = "all"
            ref = "All Cells"
            coord_ref = f"{cell_to_ref(0, 0)}:{cell_to_ref(max_r, max_c)}"
        elif col_selected:
            kind = "column"
            c1 = col_index_to_letter(min_c)
            c2 = col_index_to_letter(max_c)
            ref = f"Column {c1}" if min_c == max_c else f"Columns {c1}:{c2}"
            coord_ref = f"{c1}:{c1}" if min_c == max_c else f"{c1}:{c2}"
        elif row_selected:
            kind = "row"
            r1, r2 = min_r + 1, max_r + 1
            ref = f"Row {r1}" if min_r == max_r else f"Rows {r1}:{r2}"
            coord_ref = f"{r1}:{r1}" if min_r == max_r else f"{r1}:{r2}"
        elif (min_r, min_c) == (max_r, max_c):
            kind = "cell"
            c_ref = cell_to_ref(min_r, min_c)
            ref = c_ref
            coord_ref = c_ref
        else:
            kind = "range"
            r_ref = f"{cell_to_ref(min_r, min_c)}:{cell_to_ref(max_r, max_c)}"
            ref = r_ref
            coord_ref = r_ref

        headers: List[str] = []
        for c in range(min_c, min(max_c + 1, min_c + 50)):
            val = self.engine.get_value(0, c)
            if val not in (None, ""):
                disp = format_cell_display(val, self.engine.cell_styles.get((0, c)))
                if disp:
                    headers.append(disp)

        return {
            "bounds": bounds,
            "min_r": min_r,
            "min_c": min_c,
            "max_r": max_r,
            "max_c": max_c,
            "all_selected": all_selected,
            "col_selected": col_selected,
            "row_selected": row_selected,
            "kind": kind,
            "ref": ref,
            "coord_ref": coord_ref,
            "headers": headers,
        }

    _selected_selection_info = get_selection_info_dict

    def _build_selection_state(self, sel_info: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
        info = sel_info if sel_info is not None else self.get_selection_info_dict()
        cur = self.table_view.currentIndex()
        r = cur.row() if cur.isValid() else 0
        c = cur.column() if cur.isValid() else 0
        st = self.engine.cell_styles.get((r, c), {})
        align = st.get("align")
        if not align:
            val = self.engine.get_value(r, c)
            align = (
                "right"
                if (isinstance(val, (int, float)) and not isinstance(val, bool))
                else "left"
            )
        freeze_top = bool(
            self.meta.get("freeze_top_row", False)
            or int(self.meta.get("frozen_row", 0) or 0) > 0
        )
        return {
            "bold": bool(st.get("bold", False)),
            "italic": bool(st.get("italic", False)),
            "underline": bool(st.get("underline", False)),
            "align": align,
            "format": st.get("format", "general"),
            "freezeTopRow": freeze_top,
            "canUndo": self.model.can_undo(),
            "canRedo": self.model.can_redo(),
            "selectionLabel": info["ref"],
            "selectionKind": info["kind"],
            "selectionCoordRef": info["coord_ref"],
        }

    def get_selection_state(self) -> Dict[str, Any]:
        """Return formatting, undo/redo, and selection metadata for the ribbon/AI dock."""
        if self._sel_timer.isActive():
            self._flush_selection_info()
        return self._build_selection_state()

    def _on_selection_changed(self, _current: QModelIndex, _previous: QModelIndex) -> None:
        self._sync_formula_bar_from_current()
        self._emit_selection_info()

    def _sync_formula_bar_from_current(self) -> None:
        cur = self.table_view.currentIndex()
        if not cur.isValid():
            self.cell_ref_label.setText("A1")
            self.formula_edit.setText("")
            return
        r, c = cur.row(), cur.column()
        self.cell_ref_label.setText(cell_to_ref(r, c))
        self.formula_edit.setText(self.engine.get_raw(r, c))

    def _emit_selection_info(self) -> None:
        self._summary_timer.stop()
        self._summary = None
        self._sel_timer.start()

    def _continue_summary(self):
        if self._summary is None:
            return
        try:
            result = next(self._summary)
        except (StopIteration, RuntimeError):
            self._summary = None
            return
        if result is None:
            self._summary_timer.start(1)
        else:
            self._summary = None
            self.selectionInfoChanged.emit(result)

    def _summarize(self, bounds, ref):
        (r0, c0), (r1, c1) = bounds
        area = (r1 - r0 + 1) * (c1 - c0 + 1)
        engine = self.engine
        coords = (engine.raw_cells if area > max(64, len(engine.raw_cells))
                  else ((r, c) for r in range(r0, r1 + 1) for c in range(c0, c1 + 1)))
        count, total = 0, 0.0
        deadline = perf_counter() + 0.003
        for r, c in coords:
            if perf_counter() >= deadline:
                yield None
                deadline = perf_counter() + 0.003
            if r0 <= r <= r1 and c0 <= c <= c1:
                value = engine.get_value(r, c)
                if type(value) in (int, float):
                    count += 1
                    total += value
        yield (f"{ref} | Count: {count} | Sum: {total:,.4g} | Avg: {total/count:,.4g}"
               if count else f"{ref} ({area} cells)")

    def _flush_selection_info(self) -> None:
        self._summary_timer.stop()
        self._summary = None
        if self._sel_timer.isActive():
            self._sel_timer.stop()
        sel_info = self.get_selection_info_dict()
        (min_r, min_c), (max_r, max_c) = sel_info["bounds"]
        if (min_r, min_c) == (max_r, max_c):
            ref = cell_to_ref(min_r, min_c)
            val = self.engine.get_value(min_r, min_c)
            st = self.engine.cell_styles.get((min_r, min_c))
            disp = format_cell_display(val, st)
            info = f"{ref}: {disp}" if disp else ref
        else:
            ref = sel_info["ref"]
            self._summary = self._summarize(sel_info["bounds"], ref)
            self.selectionStateChanged.emit(self._build_selection_state(sel_info))
            self._continue_summary()
            if self._summary is not None:
                self.selectionInfoChanged.emit(f"{ref} | Calculating…")
            return
        self.selectionInfoChanged.emit(info)
        self.selectionStateChanged.emit(self._build_selection_state(sel_info))

    def _validation_failed(self, error):
        self._sync_formula_bar_from_current()
        QMessageBox.warning(self, "Data validation", error)

    def _commit_formula_bar(self) -> None:
        cur = self.table_view.currentIndex()
        if not cur.isValid():
            cur = self.model.index(0, 0)
        self.model.setData(cur, self.formula_edit.text(), Qt.ItemDataRole.EditRole)
        self.table_view.setFocus()

    def _on_model_modified(self) -> None:
        self._cached_ai_ctx_chars = None
        if not self._modified:
            self._modified = True
            self.modifiedChanged.emit(True)
        self._sync_formula_bar_from_current()
        self._flush_selection_info()

    def _on_model_data_changed(self, _tl: QModelIndex, _br: QModelIndex, _roles=None) -> None:
        pass

    # --------------------------------------------------------- Formatting & Structure

    def _apply_style(self, key: str, value: Any, toggle: bool = False) -> None:
        coords = self._selected_coords()
        self.model.apply_style_to_cells(coords, key, value, toggle=toggle)

    def toggle_bold(self) -> None:
        self._apply_style("bold", True, toggle=True)

    def toggle_italic(self) -> None:
        self._apply_style("italic", True, toggle=True)

    def toggle_underline(self) -> None:
        self._apply_style("underline", True, toggle=True)

    def set_alignment(self, align: str) -> None:
        norm = (align or "left").strip().lower()
        if norm in ("left", "center", "right"):
            self._apply_style("align", norm)

    def pick_fill_color(self) -> None:
        color = QColorDialog.getColor(QColor("#fef08a"), self, "Select Cell Fill Color")
        if color.isValid():
            self._apply_style("bg", color.name())

    _pick_fill_color = pick_fill_color

    def pick_text_color(self) -> None:
        color = QColorDialog.getColor(QColor("#0f172a"), self, "Select Cell Text Color")
        if color.isValid():
            self._apply_style("fg", color.name())

    _pick_text_color = pick_text_color

    def clear_formatting(self) -> None:
        self.model.clear_styles(self._selected_coords())

    def set_number_format(self, fmt: str) -> None:
        norm = (fmt or "general").strip().lower()
        self._apply_style("format", norm)

    def increase_decimals(self) -> None:
        self.model.adjust_decimals(self._selected_coords(), 1)

    def decrease_decimals(self) -> None:
        self.model.adjust_decimals(self._selected_coords(), -1)

    def _restore_current_cell(self, row: int, col: int) -> None:
        """Restore active index and selection to *(row, col)* and re-sync the formula bar."""
        r = max(0, min(self.model.rowCount() - 1, row))
        c = max(0, min(self.model.columnCount() - 1, col))
        idx = self.model.index(r, c)
        self.table_view.setCurrentIndex(idx)
        sel_model = self.table_view.selectionModel()
        if sel_model is not None:
            sel_model.select(idx, QItemSelectionModel.SelectionFlag.ClearAndSelect)
        self._sync_formula_bar_from_current()
        self._flush_selection_info()

    def insert_row_below(self) -> None:
        cur = self.table_view.currentIndex()
        r = cur.row() if cur.isValid() else (self.model.rowCount() - 1)
        c = cur.column() if cur.isValid() else 0
        self.model.structural_edit("row", r + 1, 1)
        self._restore_current_cell(r, c)

    _insert_row_below = insert_row_below

    def insert_row_above(self) -> None:
        cur = self.table_view.currentIndex()
        r = cur.row() if cur.isValid() else 0
        c = cur.column() if cur.isValid() else 0
        self.model.structural_edit("row", r, 1)
        self._restore_current_cell(r, c)

    def delete_selected_rows(self) -> None:
        cur = self.table_view.currentIndex()
        r = cur.row() if cur.isValid() else 0
        c = cur.column() if cur.isValid() else 0
        (min_r, _), (max_r, _) = self._selected_bounds()
        count = max_r - min_r + 1
        self.model.structural_edit("row", min_r, -count)
        target_r = r if r < min_r else (min_r if r <= max_r else r - count)
        self._restore_current_cell(target_r, c)

    _delete_selected_rows = delete_selected_rows

    def insert_col_right(self) -> None:
        cur = self.table_view.currentIndex()
        r = cur.row() if cur.isValid() else 0
        c = cur.column() if cur.isValid() else (self.model.columnCount() - 1)
        self.model.structural_edit("col", c + 1, 1)
        self._restore_current_cell(r, c)

    _insert_col_right = insert_col_right

    def insert_col_left(self) -> None:
        cur = self.table_view.currentIndex()
        r = cur.row() if cur.isValid() else 0
        c = cur.column() if cur.isValid() else 0
        self.model.structural_edit("col", c, 1)
        self._restore_current_cell(r, c)

    def delete_selected_cols(self) -> None:
        cur = self.table_view.currentIndex()
        r = cur.row() if cur.isValid() else 0
        c = cur.column() if cur.isValid() else 0
        (_, min_c), (_, max_c) = self._selected_bounds()
        count = max_c - min_c + 1
        self.model.structural_edit("col", min_c, -count)
        target_c = c if c < min_c else (min_c if c <= max_c else c - count)
        self._restore_current_cell(r, target_c)

    _delete_selected_cols = delete_selected_cols

    def sort_active_column(self, ascending: bool = True) -> bool:
        """Sort rows on the active column ascending (*A-Z*) or descending (*Z-A*)."""
        cur = self.table_view.currentIndex()
        active_col = cur.column() if cur.isValid() else 0
        bounds = self._selected_bounds()
        freeze_top = bool(self.meta.get("freeze_top_row", False))
        return self.model.sort_by_column(
            active_col=active_col,
            ascending=ascending,
            bounds=bounds,
            freeze_top_row=freeze_top,
        )

    def auto_fit_columns(self, cols: Optional[List[int]] = None) -> None:
        """Auto-fit column widths from populated ``raw_cells`` and Row 0 headers."""
        base_font = self.table_view.font()
        fm = QFontMetrics(base_font)
        bold_font = QFont(base_font)
        bold_font.setBold(True)
        fm_bold = QFontMetrics(bold_font)

        target_cols = set(cols) if cols is not None else None
        col_widths: Dict[int, int] = {}

        for (r, c) in self.engine.raw_cells.keys():
            if target_cols is not None and c not in target_cols:
                continue
            val = self.engine.get_value(r, c)
            st = self.engine.cell_styles.get((r, c))
            disp = format_cell_display(val, st)
            if not disp:
                continue
            use_fm = fm_bold if (st and st.get("bold")) else fm
            w = use_fm.horizontalAdvance(disp) + 20
            if w > col_widths.get(c, 0):
                col_widths[c] = w

        # Also check Row 0 headers / column letter headers for explicit or populated cols
        check_cols = cols if cols is not None else list(col_widths.keys())
        for c in check_cols:
            v0 = self.engine.get_value(0, c)
            if v0 not in (None, ""):
                st0 = self.engine.cell_styles.get((0, c))
                d0 = format_cell_display(v0, st0)
                if d0:
                    w0 = (fm_bold if (st0 and st0.get("bold")) else fm).horizontalAdvance(d0) + 20
                    if w0 > col_widths.get(c, 0):
                        col_widths[c] = w0
            if c not in col_widths and cols is not None:
                col_widths[c] = fm.horizontalAdvance(col_index_to_letter(c)) + 24

        if not col_widths:
            return

        factor = max(0.5, self._zoom_pct / 100.0)
        min_w = int(round(60 * factor))
        max_w = int(round(320 * factor))
        h_hdr = self.table_view.horizontalHeader()
        h_hdr.setUpdatesEnabled(False)
        try:
            for c, w in col_widths.items():
                if 0 <= c < self.model.columnCount():
                    clamped = max(min_w, min(max_w, int(w)))
                    if h_hdr.sectionSize(c) != clamped:
                        h_hdr.resizeSection(c, clamped)
        finally:
            h_hdr.setUpdatesEnabled(True)

    def toggle_freeze_top_row(self, checked: Optional[bool] = None) -> None:
        """Toggle freeze-top-row state in metadata and emit ``selectionStateChanged``."""
        cur = bool(
            self.meta.get("freeze_top_row", False)
            or int(self.meta.get("frozen_row", 0) or 0) > 0
        )
        new_val = (not cur) if checked is None else bool(checked)
        self.meta["freeze_top_row"] = new_val
        self.meta["frozen_row"] = 1 if new_val else 0
        if not self._modified:
            self._modified = True
            self.modifiedChanged.emit(True)
        self.selectionStateChanged.emit(self.get_selection_state())

    def insert_quick_formula(self, func_name: str) -> None:
        """Insert an AutoSum/aggregate formula or function template into cell/formula bar."""
        fn = (func_name or "").strip().upper()
        if not fn:
            return
        if fn in ("SUM", "AVERAGE", "COUNT", "MIN", "MAX"):
            (min_r, min_c), (max_r, max_c) = self._selected_bounds()
            if max_r > min_r or max_c > min_c:
                target_r, target_c = (
                    (max_r + 1, min_c) if max_r > min_r else (min_r, max_c + 1)
                )
                formula = f"={fn}({cell_to_ref(min_r, min_c)}:{cell_to_ref(max_r, max_c)})"
                self.model.ensure_dimensions(target_r + 1, target_c + 1)
                idx = self.model.index(target_r, target_c)
                self.model.setData(idx, formula, Qt.ItemDataRole.EditRole)
                self._restore_current_cell(target_r, target_c)
                self.table_view.scrollTo(idx)
                return

            r, c = min_r, min_c

            def _is_num_cell(rr: int, cc: int) -> bool:
                if (rr, cc) not in self.engine.raw_cells:
                    return False
                val = self.engine.get_value(rr, cc)
                return isinstance(val, (int, float)) and not isinstance(val, bool)

            top_r = r
            rr = r - 1
            while rr >= 0 and _is_num_cell(rr, c):
                top_r = rr
                rr -= 1
            if top_r < r:
                formula = f"={fn}({cell_to_ref(top_r, c)}:{cell_to_ref(r - 1, c)})"
                idx = self.model.index(r, c)
                self.model.setData(idx, formula, Qt.ItemDataRole.EditRole)
                self._sync_formula_bar_from_current()
                return

            left_c = c
            cc = c - 1
            while cc >= 0 and _is_num_cell(r, cc):
                left_c = cc
                cc -= 1
            if left_c < c:
                formula = f"={fn}({cell_to_ref(r, left_c)}:{cell_to_ref(r, c - 1)})"
                idx = self.model.index(r, c)
                self.model.setData(idx, formula, Qt.ItemDataRole.EditRole)
                self._sync_formula_bar_from_current()
                return

            self.formula_edit.setText(f"={fn}(")
            self.formula_edit.setFocus()
            self.formula_edit.setCursorPosition(len(self.formula_edit.text()))
            return

        tmpl = self._FORMULA_TEMPLATES.get(fn, f"={fn}(")
        self.formula_edit.setText(tmpl)
        self.formula_edit.setFocus()
        self.formula_edit.setCursorPosition(len(tmpl))

    def copy_markdown_table(self) -> None:
        md = engine_to_markdown_table(
            self.engine,
            max_rows=self.model.rowCount(),
            max_cols=self.model.columnCount(),
        )
        if not md:
            return
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText(md)

    _copy_markdown_table = copy_markdown_table

    def get_ai_selection_reference_text(self, mode: str = "refer") -> str:
        """Build a reference or prompt snippet describing the active selection for AI Chat."""
        info = self.get_selection_info_dict()
        ref = info["ref"]
        coord_ref = info["coord_ref"]
        headers = info["headers"]
        hdr_note = f" (headers: {', '.join(headers[:6])})" if headers else ""
        target = (
            ref
            if (not coord_ref or coord_ref == ref or coord_ref in ref)
            else f"{ref} ({coord_ref})"
        )
        norm_mode = (mode or "refer").strip().lower()
        if norm_mode == "populate":
            return f"Please populate {target}{hdr_note} "
        if norm_mode == "formula":
            return f"Suggest an Excel formula for {target}{hdr_note}: "
        return target

    # --------------------------------------------------------- Context Menus

    def _create_context_menu(self) -> QMenu:
        menu = QMenu(self)
        if self._is_dark:
            menu.setStyleSheet(
                "QMenu { background-color: #1e293b; color: #e2e8f0; "
                "border: 1px solid #334155; padding: 4px; }"
                "QMenu::item { padding: 5px 18px; border-radius: 3px; }"
                "QMenu::item:selected { background-color: #334155; color: #f8fafc; }"
                "QMenu::separator { height: 1px; background: #334155; margin: 4px 8px; }"
            )
        else:
            menu.setStyleSheet(
                "QMenu { background-color: #ffffff; color: #0f172a; "
                "border: 1px solid #cbd5e1; padding: 4px; }"
                "QMenu::item { padding: 5px 18px; border-radius: 3px; }"
                "QMenu::item:selected { background-color: #e2e8f0; color: #0f172a; }"
                "QMenu::separator { height: 1px; background: #e2e8f0; margin: 4px 8px; }"
            )
        return menu

    def _emit_ai_refer(self, mode: str) -> None:
        self.aiReferSelectionRequested.emit(mode, self.get_ai_selection_reference_text(mode))

    def _show_grid_context_menu(self, pos) -> None:
        idx = self.table_view.indexAt(pos)
        sel_model = self.table_view.selectionModel()
        if idx.isValid() and sel_model is not None and not sel_model.isSelected(idx):
            self._restore_current_cell(idx.row(), idx.column())

        info = self.get_selection_info_dict()
        ref = info["ref"]

        menu = self._create_context_menu()
        menu.addAction(f"Refer to {ref} in AI Chat", lambda: self._emit_ai_refer("refer"))
        menu.addAction(f"Ask AI to Populate {ref}...", lambda: self._emit_ai_refer("populate"))
        menu.addAction(f"Ask AI for Formula in {ref}", lambda: self._emit_ai_refer("formula"))
        menu.addSeparator()
        menu.addAction("Cut", self._cut_selection)
        menu.addAction("Copy", self._copy_selection)
        menu.addAction("Paste", self._paste_clipboard)
        menu.addAction("Clear Cells", self._clear_selected_cells)
        menu.addSeparator()
        menu.addAction("Insert Row Above", self.insert_row_above)
        menu.addAction("Insert Row Below", self.insert_row_below)
        menu.addAction("Delete Row(s)", self.delete_selected_rows)
        menu.addAction("Insert Col Left", self.insert_col_left)
        menu.addAction("Insert Col Right", self.insert_col_right)
        menu.addAction("Delete Col(s)", self.delete_selected_cols)
        menu.addSeparator()
        menu.addAction("Sort A-Z", lambda: self.sort_active_column(ascending=True))
        menu.addAction("Sort Z-A", lambda: self.sort_active_column(ascending=False))
        menu.addAction("Auto-Fit Columns", self.auto_fit_columns)
        menu.exec(self.table_view.viewport().mapToGlobal(pos))

    def _show_col_header_context_menu(self, pos) -> None:
        h_hdr = self.table_view.horizontalHeader()
        c = h_hdr.logicalIndexAt(pos)
        if c < 0:
            return
        self.table_view.selectColumn(c)
        self._flush_selection_info()
        col_l = col_index_to_letter(c)

        menu = self._create_context_menu()
        menu.addAction(f"Refer to Column {col_l} in AI Chat", lambda: self._emit_ai_refer("refer"))
        menu.addAction(
            f"Ask AI to Populate Column {col_l}...", lambda: self._emit_ai_refer("populate")
        )
        menu.addSeparator()
        menu.addAction("Insert Col Left", self.insert_col_left)
        menu.addAction("Insert Col Right", self.insert_col_right)
        menu.addAction("Delete Col", self.delete_selected_cols)
        menu.addSeparator()
        menu.addAction("Sort A-Z", lambda: self.sort_active_column(ascending=True))
        menu.addAction("Sort Z-A", lambda: self.sort_active_column(ascending=False))
        menu.addAction("Auto-Fit Column Width", lambda: self.auto_fit_columns([c]))
        menu.exec(h_hdr.mapToGlobal(pos))

    def _show_row_header_context_menu(self, pos) -> None:
        v_hdr = self.table_view.verticalHeader()
        r = v_hdr.logicalIndexAt(pos)
        if r < 0:
            return
        self.table_view.selectRow(r)
        self._flush_selection_info()
        row_num = r + 1

        menu = self._create_context_menu()
        menu.addAction(f"Refer to Row {row_num} in AI Chat", lambda: self._emit_ai_refer("refer"))
        menu.addAction(
            f"Ask AI to Populate Row {row_num}...", lambda: self._emit_ai_refer("populate")
        )
        menu.addSeparator()
        menu.addAction("Insert Row Above", self.insert_row_above)
        menu.addAction("Insert Row Below", self.insert_row_below)
        menu.addAction("Delete Row", self.delete_selected_rows)
        menu.exec(v_hdr.mapToGlobal(pos))

    # --------------------------------------------------------- Clipboard & Undo

    def undo(self) -> None:
        self.model.undo()

    def redo(self) -> None:
        self.model.redo()

    def _clear_selected_cells(self) -> None:
        coords = self._selected_coords()
        updates = {coord: "" for coord in coords}
        self.model.set_cells_batch(updates)

    def _copy_selection(self) -> None:
        (min_r, min_c), (max_r, max_c) = self._selected_bounds()
        lines = []
        for r in range(min_r, max_r + 1):
            row_vals = [self.engine.get_raw(r, c) for c in range(min_c, max_c + 1)]
            lines.append("\t".join(row_vals))
        copied_text = "\n".join(lines)
        self._clipboard_origin = (min_r, min_c)
        self._clipboard_text = copied_text
        self._clipboard_is_cut = False
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText(copied_text)

    def _cut_selection(self) -> None:
        self._copy_selection()
        self._clipboard_is_cut = True
        self._clear_selected_cells()

    def _paste_clipboard(self) -> None:
        cb = QApplication.clipboard()
        if cb is None:
            return
        text = cb.text()
        if not text:
            return
        norm_text = text.replace("\r\n", "\n").replace("\r", "\n")
        if norm_text.endswith("\n"):
            norm_text = norm_text[:-1]
        cur = self.table_view.currentIndex()
        start_r = cur.row() if cur.isValid() else 0
        start_c = cur.column() if cur.isValid() else 0

        is_internal_copy = (
            self._clipboard_origin is not None
            and norm_text == self._clipboard_text
            and not self._clipboard_is_cut
        )
        rows_lines = norm_text.split("\n")
        updates: Dict[Tuple[int, int], str] = {}

        if is_internal_copy and len(rows_lines) == 1 and "\t" not in rows_lines[0]:
            coords = self._selected_coords()
            src_r, src_c = self._clipboard_origin
            raw_val = rows_lines[0]
            if len(coords) > 1:
                for r, c in coords:
                    val = (
                        shift_formula_references(raw_val, r - src_r, c - src_c)
                        if raw_val.startswith("=")
                        else raw_val
                    )
                    updates[(r, c)] = val
            else:
                dr = start_r - src_r
                dc = start_c - src_c
                val = (
                    shift_formula_references(raw_val, dr, dc)
                    if raw_val.startswith("=") and (dr != 0 or dc != 0)
                    else raw_val
                )
                updates[(start_r, start_c)] = val
        else:
            if is_internal_copy:
                dr = start_r - self._clipboard_origin[0]
                dc = start_c - self._clipboard_origin[1]
            else:
                dr, dc = 0, 0
            for r_off, line in enumerate(rows_lines):
                for c_off, val in enumerate(line.split("\t")):
                    if isinstance(val, str) and val.startswith("=") and (dr != 0 or dc != 0):
                        val = shift_formula_references(val, dr, dc)
                    updates[(start_r + r_off, start_c + c_off)] = val

        if self._clipboard_is_cut and norm_text == self._clipboard_text:
            self._clipboard_is_cut = False
        self.model.set_cells_batch(updates)

    def _reset_header_sizes(self) -> None:
        """Reset all horizontal and vertical header section sizes to defaults."""
        h_hdr = self.table_view.horizontalHeader()
        v_hdr = self.table_view.verticalHeader()
        factor = max(0.5, self._zoom_pct / 100.0)
        def_col = max(24, int(round(self.DEFAULT_COL_WIDTH * factor)))
        def_row = max(14, int(round(self.DEFAULT_ROW_HEIGHT * factor)))
        self.table_view.setUpdatesEnabled(False)
        h_hdr.setUpdatesEnabled(False)
        v_hdr.setUpdatesEnabled(False)
        try:
            h_hdr.setDefaultSectionSize(def_col)
            v_hdr.setDefaultSectionSize(def_row)
            for c in range(self.model.columnCount()):
                if h_hdr.sectionSize(c) != def_col:
                    h_hdr.resizeSection(c, def_col)
            for r in range(self.model.rowCount()):
                if v_hdr.sectionSize(r) != def_row:
                    v_hdr.resizeSection(r, def_row)
        finally:
            v_hdr.setUpdatesEnabled(True)
            h_hdr.setUpdatesEnabled(True)
            self.table_view.setUpdatesEnabled(True)

    reset_header_sizes = _reset_header_sizes

    # --------------------------------------------------------- Public File & AI API

    def load_file(self, filepath: str) -> bool:
        """Load ``.xlsx/.csv/.tsv/.mdsheet`` workbook into the model."""
        try:
            loaded_sheets, active_idx = load_workbook_to_engines(filepath)
        except Exception as exc:
            QMessageBox.critical(self, "Load Spreadsheet Failed", str(exc))
            return False

        self._xsheet_eval_stack.clear()
        new_sheets: List[_WorksheetState] = []
        for sheet_name, eng, s_meta in loaded_sheets:
            _, _, max_r, max_c = eng.get_bounding_box()
            rows = max(200, max_r + 25)
            cols = max(26, max_c + 6)
            meta_copy = dict(s_meta or {})
            meta_copy["sheet_name"] = sheet_name
            new_sheets.append(
                _WorksheetState(
                    name=sheet_name,
                    engine=eng,
                    meta=meta_copy,
                    rows=rows,
                    cols=cols,
                )
            )
        if not new_sheets:
            new_sheets.append(
                _WorksheetState(
                    name="Sheet1",
                    engine=FormulaEngine(),
                    meta={"sheet_name": "Sheet1"},
                    rows=200,
                    cols=26,
                )
            )
            active_idx = 0

        if not (0 <= active_idx < len(new_sheets)):
            active_idx = 0

        self._sheets = new_sheets
        self._protected_paths.clear()
        self._relink_all_sheets()
        self.file_path = filepath
        self._active_sheet_idx = active_idx
        target = self._sheets[active_idx]
        self.meta = target.meta
        self._cached_ai_ctx_chars = None

        if target.engine.has_cross_sheet_formulas():
            self._xsheet_eval_stack.clear()
            target.engine.invalidate_cross_sheet_formulas()

        self._rebuild_sheet_tab_bar()
        self.model.charts = self.meta.setdefault("charts", [])
        self.model.swap_worksheet(
            target.engine,
            target.rows,
            target.cols,
            target.undo_stack,
            target.redo_stack,
        )
        self._apply_sheet_header_sizes(target.meta)

        self._modified = False
        self.modifiedChanged.emit(False)
        self._select_initial_cell()
        self.activeSheetChanged.emit(target.name)
        return True

    def save_file(self, filepath: str) -> bool:
        """Save the workbook sheets to ``.xlsx/.csv/.tsv/.mdsheet``."""
        if self.is_partial_export(filepath):
            return False
        if not self._write_workbook(filepath):
            return False
        self.file_path = filepath
        self._modified = False
        self.modifiedChanged.emit(False)
        return True

    def is_partial_export(self, filepath: str) -> bool:
        if not filepath.lower().endswith((".csv", ".tsv")):
            return False
        return (self.sheet_count() > 1 or bool(self.model.charts or self.meta.get("other_charts"))
                or any("number_range" in st or "highlight_above" in st
                       for st in self.engine.cell_styles.values()))

    def export_active_sheet(self, filepath: str) -> bool:
        """Export delimited data without changing workbook identity or saved state."""
        return filepath.lower().endswith((".csv", ".tsv")) and self._write_workbook(filepath)

    def export_pdf(
        self,
        output_path: str,
        callback: Optional[Callable[[str, bool], None]] = None,
        *,
        all_sheets: bool = False,
    ) -> None:
        """Export the active sheet or entire workbook to PDF."""
        ok = False
        try:
            self._snapshot_current_sheet_state()
            self._xsheet_eval_stack.clear()
            for ws in self._sheets:
                if ws.engine.has_cross_sheet_formulas():
                    ws.engine.invalidate_cross_sheet_formulas()
            os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
            from core.spreadsheet_export import export_spreadsheet_pdf

            title = getattr(self, "tab_title", None) or (
                os.path.basename(self.file_path) if self.file_path else "Spreadsheet"
            )
            ok, _ = export_spreadsheet_pdf(
                self._sheets,
                self._active_sheet_idx,
                output_path,
                all_sheets=all_sheets,
                title=title,
            )
        except Exception:
            ok = False
        if callback is not None:
            callback(output_path, bool(ok))

    def export_html(self, output_path: str, *, all_sheets: bool = False) -> None:
        """Export the active sheet or entire workbook to standalone HTML."""
        self._snapshot_current_sheet_state()
        self._xsheet_eval_stack.clear()
        for ws in self._sheets:
            if ws.engine.has_cross_sheet_formulas():
                ws.engine.invalidate_cross_sheet_formulas()
        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
        from core.spreadsheet_export import export_spreadsheet_html

        title = getattr(self, "tab_title", None) or (
            os.path.basename(self.file_path) if self.file_path else "Spreadsheet"
        )
        export_spreadsheet_html(
            self._sheets,
            self._active_sheet_idx,
            output_path,
            all_sheets=all_sheets,
            title=title,
        )

    def _write_workbook(self, filepath: str) -> bool:
        self._snapshot_current_sheet_state()
        try:
            sheets = [(s.name, s.engine, s.meta) for s in self._sheets]
            save_atomic(filepath, lambda path: save_workbook_to_spreadsheet(
                sheets, path, active_index=self._active_sheet_idx
            ), self._protected_paths)
            return True
        except Exception as exc:
            QMessageBox.critical(self, "Save Spreadsheet Failed", str(exc))
            return False

    def new_empty(self, rows: int = 100, cols: int = 26) -> None:
        """Reset to an empty single-sheet workbook of size ``rows`` x ``cols``."""
        self.file_path = None
        self._protected_paths.clear()
        self.meta = {"sheet_name": "Sheet1"}
        self._cached_ai_ctx_chars = None
        self._xsheet_eval_stack.clear()
        fresh_engine = FormulaEngine()
        ws = _WorksheetState(
            name="Sheet1",
            engine=fresh_engine,
            meta=self.meta,
            rows=rows,
            cols=cols,
        )
        self._sheets = [ws]
        self._active_sheet_idx = 0
        self._relink_all_sheets()
        self._rebuild_sheet_tab_bar()
        self.model.charts = self.meta.setdefault("charts", [])
        self.model.swap_worksheet(
            fresh_engine,
            rows,
            cols,
            ws.undo_stack,
            ws.redo_stack,
        )
        self._apply_sheet_header_sizes({})
        self.find_status_label.setText("")
        self._modified = False
        self.modifiedChanged.emit(False)
        self._select_initial_cell()
        self.activeSheetChanged.emit("Sheet1")

    def speech_text(self, selection=False):
        """Read displayed cell values in row order, including zero and false."""
        coords = self._selected_coords() if selection else self.engine.raw_cells
        rows = {}
        for r, c in sorted(coords):
            value = self.engine.get_value(r, c)
            if value is not None and value != "":
                text = format_cell_display(value, self.engine.cell_styles.get((r, c)))
                rows.setdefault(r, []).append(text)
        return "\n".join(", ".join(values) for values in rows.values())

    def get_cached_context_char_count(self) -> int:
        """Return a cached O(len(raw_cells)) character estimate of AI sheet context."""
        if self._cached_ai_ctx_chars is not None:
            return self._cached_ai_ctx_chars
        total = 320 + sum(len(str(raw)) + 10 for ws in self._sheets
                          for raw in ws.engine.raw_cells.values())
        self._cached_ai_ctx_chars = total
        return total

    def get_ai_context(self, query="", limit=48000, reference=False) -> str:
        """Serialize active spreadsheet cells, formulas, and selection for AI context."""
        name = os.path.basename(self.file_path) if self.file_path else "Untitled Sheet"
        lines = [f"# Spreadsheet: {name}"]

        if len(self._sheets) > 1:
            sheet_parts: List[str] = []
            for i, ws in enumerate(self._sheets):
                r_cnt = self.model.rowCount() if i == self._active_sheet_idx else ws.rows
                c_cnt = self.model.columnCount() if i == self._active_sheet_idx else ws.cols
                if i == self._active_sheet_idx:
                    sheet_parts.append(f"{ws.name} (active, {r_cnt}x{c_cnt})")
                else:
                    sheet_parts.append(f"{ws.name} ({r_cnt}x{c_cnt})")
            lines.append(f"Workbook Sheets ({len(self._sheets)}): " + ", ".join(sheet_parts))

        sel_info = self.get_selection_info_dict()
        (sel_min_r, sel_min_c), (sel_max_r, sel_max_c) = sel_info["bounds"]
        lines.append(
            f"Active Selection: {sel_info['ref']} ({sel_info['kind']}, coords: {sel_info['coord_ref']})"
        )

        from core.ai_context import terms
        import re
        words = terms(query)
        ranges = []
        for address in re.findall(r"\b[A-Z]{1,3}\d+(?::[A-Z]{1,3}\d+)?\b", query.upper().replace("$", "")):
            bounds = parse_range_ref(address if ":" in address else f"{address}:{address}")
            if bounds:
                ranges.append(bounds)
        candidates = []
        for idx, ws in enumerate(self._sheets):
            active = idx == self._active_sheet_idx
            engine = self.engine if active else ws.engine
            named = ws.name.casefold() in query.casefold()
            focus = set()
            for (r, c), raw in engine.raw_cells.items():
                requested = any(a <= r <= b and x <= c <= y for (a, x), (b, y) in ranges)
                selected = active and sel_min_r <= r <= sel_max_r and sel_min_c <= c <= sel_max_c
                if requested or selected:
                    focus.update(engine._single_deps.get((r, c), ()))
                score = (100 * requested + 30 * named + 20 * selected + 5 * active
                         + 10 * (r == 0) + 4 * (c == 0) + 2 * str(raw).startswith("=")
                         + 15 * len(words & terms(str(raw))))
                candidates.append((-score, idx, r, c))
            if focus:
                candidates.extend((-45, idx, r, c) for r, c in focus if (r, c) in engine.raw_cells)

        remaining = limit - sum(map(len, lines)) - (120 if reference else 800)
        cells = {}
        for _, idx, r, c in sorted(candidates):
            if limit and remaining < 10:
                break
            if (idx, r, c) in cells:
                continue
            ws = self._sheets[idx]
            engine = self.engine if idx == self._active_sheet_idx else ws.engine
            raw = str(engine.get_raw(r, c))
            style = engine.cell_styles.get((r, c)) or {}
            display = format_cell_display(engine.get_value(r, c), style)
            value = f"{raw} => {display}" if raw.startswith("=") else display
            line = f"{ws.name}!{cell_to_ref(r, c)}: {value}"
            for key in ("number_range", "highlight_above"):
                if key in style:
                    line += f" [{key}={style[key]}]"
            if not limit or len(line) + 1 <= remaining:
                cells[idx, r, c] = line
                remaining -= len(line) + 1
        count = sum(len(ws.engine.raw_cells) for ws in self._sheets)
        lines.insert(0, f"Populated cells {len(cells)}/{count}." +
                     (" Partial context. Flag missing evidence." if len(cells) < count else ""))
        lines.extend(cells[k] for k in sorted(cells))
        if reference:
            return "\n".join(lines)
        lines.append("")
        lines.append("### Instructions for Editing or Populating the Spreadsheet:")
        lines.append("Provide updates inside a fenced `spreadsheet-edits` block using any of:")
        lines.append("- Single cell: `CELL: VALUE` (e.g. `C3: 0.8` or `D3: =AVERAGE(C2:C10)`)")
        lines.append("- Range formula fill: `RANGE: =FORMULA` (e.g. `D2:D10: =B2*C2`)")
        lines.append("- Range list fill: `RANGE: [v1, v2, ...]` (e.g. `A2:A4: [10, 20, 30]`)")
        lines.append("- Clear cell(s): `CLEAR CELL` (e.g. `CLEAR E5` or `CLEAR E5:E10`)")
        if len(self._sheets) > 1:
            lines.append(
                "- Other sheets: prefix with `SheetName!` (e.g. `'Q1 Sales'!B2: 100`)"
            )
        lines.append("```spreadsheet-edits")
        lines.append("C3: 0.8")
        lines.append("D2:D10: =B2*C2")
        lines.append("E2:E4: [100, 200, 300]")
        lines.append("CLEAR F2")
        lines.append("```")
        return "\n".join(lines)

    def apply_ai_patch(self, ai_text: str) -> Tuple[int, str]:
        """Parse AI cell patches with ``SpreadsheetPatchParser`` and confirm via Qt dialog."""
        patches = SpreadsheetPatchParser.parse_patches(ai_text or "")
        if not patches:
            return 0, "No spreadsheet cell edits found in AI reply."

        dlg = _SpreadsheetDiffQtDialog(
            self,
            self.engine,
            patches,
            dark=self._is_dark,
            sheet_resolver=self._resolve_sheet_engine,
        )
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return 0, "Cancelled."

        selected = dlg.selected_patches()
        if not selected:
            return 0, "No edits selected."

        name_to_idx = {ws.name.strip().lower(): i for i, ws in enumerate(self._sheets)}
        per_sheet_updates: Dict[int, Dict[Tuple[int, int], str]] = {}
        for coord, val in selected.items():
            sheet_name, inner_coord = SpreadsheetPatchParser.split_sheet_qualified_ref(coord)
            pos = parse_cell_ref(inner_coord)
            if pos is None:
                continue
            if sheet_name is None:
                target_idx = self._active_sheet_idx
            else:
                target_idx = name_to_idx.get(sheet_name.strip().lower())
                if target_idx is None:
                    continue
            per_sheet_updates.setdefault(target_idx, {})[pos] = val

        if not per_sheet_updates:
            return 0, "No valid cell coordinates selected."

        for idx, updates in per_sheet_updates.items():
            error = invalid_entry(self._sheets[idx].engine, updates)
            if error:
                return 0, f"{self._sheets[idx].name} — {error}"
        total_applied = 0
        other_touched = False
        for target_idx, updates in per_sheet_updates.items():
            if target_idx == self._active_sheet_idx:
                continue
            ws = self._sheets[target_idx]
            actual_updates: Dict[Tuple[int, int], str] = {}
            for (r, c), v in updates.items():
                new_raw = str(v) if v is not None else ""
                if ws.engine.get_raw(r, c) != new_raw:
                    actual_updates[(r, c)] = new_raw
            if actual_updates:
                max_r = max(r for r, _ in actual_updates)
                max_c = max(c for _, c in actual_updates)
                ws.rows = max(ws.rows, max_r + 1)
                ws.cols = max(ws.cols, max_c + 1)
                ws.engine.set_cells_incremental(actual_updates)
                total_applied += len(actual_updates)
                other_touched = True

        active_updates = per_sheet_updates.get(self._active_sheet_idx)
        if active_updates:
            total_applied += self.model.set_cells_batch(active_updates)

        if other_touched:
            if self.engine.has_cross_sheet_formulas():
                self._xsheet_eval_stack.clear()
                dirty = self.engine.invalidate_cross_sheet_formulas()
                if dirty:
                    self.model._invalidate_cache_coords(dirty)
                    self.model._emit_dirty_coords(dirty)
            self._cached_ai_ctx_chars = None
            if not self._modified:
                self._modified = True
                self.modifiedChanged.emit(True)

        if total_applied > 0:
            focus_updates = active_updates
            if not active_updates and other_touched:
                first_other_idx = next(
                    idx for idx in per_sheet_updates if idx != self._active_sheet_idx
                )
                self.switch_to_sheet(first_other_idx)
                focus_updates = per_sheet_updates[first_other_idx]
            if focus_updates:
                min_r = min(r for r, _ in focus_updates)
                max_r = max(r for r, _ in focus_updates)
                min_c = min(c for _, c in focus_updates)
                max_c = max(c for _, c in focus_updates)
                tl = self.model.index(min_r, min_c)
                br = self.model.index(max_r, max_c)
                self.table_view.setCurrentIndex(tl)
                sel_model = self.table_view.selectionModel()
                if sel_model is not None:
                    sel_model.select(
                        QItemSelection(tl, br), QItemSelectionModel.SelectionFlag.ClearAndSelect
                    )
                self.table_view.scrollTo(tl)
            self._sync_formula_bar_from_current()
            self._flush_selection_info()
        return total_applied, f"Applied {total_applied} cell edit(s)."
