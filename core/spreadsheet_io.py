"""Headless spreadsheet I/O helpers reusing FormulaEngine and coordinate utilities."""

import colorsys
import csv
import datetime
import io
import json
import math
import os
import re
import zipfile
from typing import Any, Dict, List, Optional, Tuple


def _st_module():
    """Import spreadsheet_tab symbols lazily to keep module import headless and conflict-free."""
    import spreadsheet_tab as st
    return st


def _normalize_hex_color(val: Optional[str]) -> Optional[str]:
    if not val or not isinstance(val, str):
        return None
    s = val.strip()
    if not s.startswith('#'):
        return None
    body = s[1:]
    if len(body) == 3 and re.fullmatch(r'[0-9a-fA-F]{3}', body):
        body = ''.join(ch * 2 for ch in body)
    if len(body) == 6 and re.fullmatch(r'[0-9a-fA-F]{6}', body):
        return f'#{body.lower()}'
    return None


_XLSX_INDEXED_COLORS: Tuple[str, ...] = (
    '#000000', '#ffffff', '#ff0000', '#00ff00', '#0000ff', '#ffff00', '#ff00ff', '#00ffff',
    '#000000', '#ffffff', '#ff0000', '#00ff00', '#0000ff', '#ffff00', '#ff00ff', '#00ffff',
    '#800000', '#008000', '#000080', '#808000', '#800080', '#008080', '#c0c0c0', '#808080',
    '#9999ff', '#993366', '#ffffcc', '#ccffff', '#660066', '#ff8080', '#0066cc', '#ccccff',
    '#000080', '#ff00ff', '#ffff00', '#00ffff', '#800080', '#800000', '#008080', '#0000ff',
    '#00ccff', '#ccffff', '#ccffcc', '#ffff99', '#99ccff', '#ff99cc', '#cc99ff', '#ffcc99',
    '#3366ff', '#33cccc', '#99cc00', '#ffcc00', '#ff9900', '#ff6600', '#666699', '#969696',
    '#003366', '#339966', '#003300', '#333300', '#993300', '#993366', '#333399', '#333333',
)

_OFFICE_THEME_PALETTE: Dict[int, str] = {
    0: '#ffffff',
    1: '#000000',
    2: '#e7e6e6',
    3: '#44546a',
    4: '#4472c4',
    5: '#ed7d31',
    6: '#a5a5a5',
    7: '#ffc000',
    8: '#5b9bd5',
    9: '#70ad47',
}


def _apply_office_tint(hex_color: str, tint: float) -> str:
    """Apply OOXML luminance tint (-1.0..+1.0) to a '#rrggbb' color."""
    if not tint:
        return hex_color
    t = max(-1.0, min(1.0, float(tint)))
    r = int(hex_color[1:3], 16) / 255.0
    g = int(hex_color[3:5], 16) / 255.0
    b = int(hex_color[5:7], 16) / 255.0
    h, lum, s = colorsys.rgb_to_hls(r, g, b)
    if t < 0:
        lum = lum * (1.0 + t)
    else:
        lum = lum * (1.0 - t) + t
    lum = max(0.0, min(1.0, lum))
    nr, ng, nb = colorsys.hls_to_rgb(h, lum, s)
    ri = max(0, min(255, int(round(nr * 255.0))))
    gi = max(0, min(255, int(round(ng * 255.0))))
    bi = max(0, min(255, int(round(nb * 255.0))))
    return f'#{ri:02x}{gi:02x}{bi:02x}'


def _extract_xlsx_rgb(color_obj) -> Optional[str]:
    if color_obj is None:
        return None
    ctype = getattr(color_obj, 'type', None)
    if ctype == 'rgb':
        rgb = str(getattr(color_obj, 'rgb', '') or '').strip()
        if len(rgb) == 8 and rgb != '00000000':
            return _normalize_hex_color('#' + rgb[2:])
        if len(rgb) == 6:
            return _normalize_hex_color('#' + rgb)
        return None
    if ctype == 'indexed':
        try:
            idx = int(getattr(color_obj, 'indexed', -1))
        except (TypeError, ValueError):
            return None
        if 0 <= idx < len(_XLSX_INDEXED_COLORS):
            return _XLSX_INDEXED_COLORS[idx]
        return None
    if ctype == 'theme':
        try:
            theme_idx = int(getattr(color_obj, 'theme', -1))
        except (TypeError, ValueError):
            return None
        base_hex = _OFFICE_THEME_PALETTE.get(theme_idx)
        if not base_hex:
            return None
        try:
            tint = float(getattr(color_obj, 'tint', 0.0) or 0.0)
        except (TypeError, ValueError):
            tint = 0.0
        return _apply_office_tint(base_hex, tint)
    return None


_XLSX_NUMBER_RE = re.compile(r'^-?(0|[1-9][0-9]*)(\.[0-9]+)?([eE][+-]?[0-9]+)?$')


def _xlsx_value_from_raw(raw: Any) -> Any:
    if not isinstance(raw, str):
        return raw
    if raw.startswith('='):
        return raw
    if raw.startswith("'"):
        return raw[1:]
    txt = raw.strip()
    if _XLSX_NUMBER_RE.match(txt):
        try:
            if re.fullmatch(r'-?(0|[1-9][0-9]*)', txt):
                return int(txt)
            val = float(txt)
            return val if math.isfinite(val) else raw
        except ValueError:
            return raw
    return raw


def _split_md_pipe_row(line: str) -> List[str]:
    s = line.strip()
    if s.startswith('|'):
        s = s[1:]
    if s.endswith('|') and not s.endswith('\\|'):
        s = s[:-1]
    return [c.strip().replace(r'\|', '|') for c in re.split(r'(?<!\\)\|', s)]


def _is_md_pipe_sep(line: str) -> bool:
    if '|' not in line:
        return False
    cells = _split_md_pipe_row(line)
    while cells and not cells[-1].strip():
        cells.pop()
    return bool(cells) and all(bool(re.fullmatch(r':?-{1,}:?', c.strip())) for c in cells)


def _format_cell_display(val: Any, style: Optional[Dict[str, Any]] = None) -> str:
    if val is None or val == '':
        return ''
    st = style or {}
    fmt = st.get('format', 'general')
    dec_places = st.get('decimal_places')

    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if fmt == 'currency':
            dp = int(dec_places) if isinstance(dec_places, int) and dec_places >= 0 else 2
            if val < 0:
                return f'-${abs(val):,.{dp}f}'
            return f'${val:,.{dp}f}'
        if fmt == 'percent':
            dp = int(dec_places) if isinstance(dec_places, int) and dec_places >= 0 else 1
            return f'{val * 100:.{dp}f}%'
        if fmt == 'fixed2':
            return f'{val:,.2f}'
        if isinstance(dec_places, int) and dec_places >= 0:
            return f'{val:,.{dec_places}f}'
        if isinstance(val, float):
            if val.is_integer():
                return str(int(val))
            formatted = f'{val:.4f}'.rstrip('0').rstrip('.')
            return '0' if formatted == '-0' else formatted
        return str(val)
    return str(val)


def _default_sheet_meta(sheet_name: str = 'Sheet1') -> Dict[str, Any]:
    """Return a fresh metadata dict with default sheet layout properties."""
    return {
        'col_widths': {},
        'row_heights': {},
        'freeze_top_row': False,
        'freeze_panes': None,
        'frozen_row': 0,
        'frozen_col': 0,
        'default_wrap': False,
        'sheet_name': str(sheet_name or 'Sheet1'),
    }


def _sanitize_xlsx_sheet_title(raw_name: str, used_titles: set) -> str:
    """Sanitize and deduplicate an Excel worksheet title within 31 chars."""
    base = re.sub(r'[:\\/?*\[\]]', '_', str(raw_name or '')).strip()
    if not base:
        base = 'Sheet1'
    base = base[:31]
    if base.lower() not in used_titles:
        used_titles.add(base.lower())
        return base
    n = 2
    while True:
        suffix = f' ({n})'
        cand = f'{base[:max(0, 31 - len(suffix))]}{suffix}'
        if cand.lower() not in used_titles:
            used_titles.add(cand.lower())
            return cand
        n += 1


def _read_openpyxl_worksheet(sheet: Any, st_mod: Any) -> Tuple[Any, Dict[str, Any]]:
    """Parse a single openpyxl worksheet into a FormulaEngine and metadata dict."""
    try:
        from openpyxl.worksheet.formula import ArrayFormula
    except Exception:
        ArrayFormula = None

    engine = st_mod.FormulaEngine()
    col_letter_to_index = st_mod.col_letter_to_index
    parse_cell_ref = st_mod.parse_cell_ref
    meta = _default_sheet_meta(getattr(sheet, 'title', None) or 'Sheet1')

    for r_idx, row in enumerate(sheet.iter_rows(values_only=False)):
        for c_idx, cell in enumerate(row):
            if cell.value is not None:
                raw_cell_val = cell.value
                if ArrayFormula is not None and isinstance(raw_cell_val, ArrayFormula):
                    cell_str = getattr(raw_cell_val, 'text', str(raw_cell_val))
                    if not isinstance(cell_str, str):
                        cell_str = str(cell_str)
                elif hasattr(raw_cell_val, 'text') and not isinstance(raw_cell_val, str):
                    cell_str = str(getattr(raw_cell_val, 'text', str(raw_cell_val)))
                else:
                    cell_str = str(raw_cell_val)
                if getattr(cell, 'data_type', None) == 's' and isinstance(raw_cell_val, str):
                    s_stripped = raw_cell_val.strip()
                    if (
                        raw_cell_val.startswith(('=', "'"))
                        or re.fullmatch(r'[+-]?0[0-9]+(?:\.[0-9]+)?', s_stripped)
                        or s_stripped.upper() in ('TRUE', 'FALSE')
                    ):
                        cell_str = "'" + raw_cell_val
                engine.set_cell(r_idx, c_idx, cell_str)
                # Retain original typed values only while the raw cell is unchanged.
                if cell.data_type in ("b", "d", "s") or isinstance(
                    raw_cell_val, (bool, datetime.date, datetime.datetime)
                ):
                    meta.setdefault("xlsx_types", {})[(r_idx, c_idx)] = (
                        cell_str, raw_cell_val, cell.data_type, cell.number_format
                    )

            st: Dict[str, Any] = {}
            fill = getattr(cell, 'fill', None)
            if fill is not None and getattr(fill, 'fill_type', None) == 'solid':
                bg_hex = (
                    _extract_xlsx_rgb(getattr(fill, 'fgColor', None))
                    or _extract_xlsx_rgb(getattr(fill, 'start_color', None))
                )
                if bg_hex:
                    st['bg'] = bg_hex
            fnt = getattr(cell, 'font', None)
            if fnt is not None:
                if getattr(fnt, 'bold', False):
                    st['bold'] = True
                if getattr(fnt, 'italic', False):
                    st['italic'] = True
                ul = getattr(fnt, 'underline', None)
                if ul and ul != 'none':
                    st['underline'] = True
                fg_hex = _extract_xlsx_rgb(getattr(fnt, 'color', None))
                if fg_hex:
                    st['fg'] = fg_hex
            al = getattr(cell, 'alignment', None)
            if al is not None:
                horiz = getattr(al, 'horizontal', None)
                if horiz in ('left', 'center', 'right'):
                    st['align'] = horiz
                if getattr(al, 'wrap_text', False):
                    st['wrap'] = True
            nf = str(getattr(cell, 'number_format', '') or '')
            if nf and nf.lower() != 'general':
                meta.setdefault('raw_number_formats', {})[(r_idx, c_idx)] = nf
            if any(sym in nf for sym in ('$', '€', '£', '¥')):
                st['format'] = 'currency'
                st['format_inferred'] = 'currency'
            elif '%' in nf:
                st['format'] = 'percent'
                st['format_inferred'] = 'percent'
            elif '0.00' in nf:
                st['format'] = 'fixed2'
                st['format_inferred'] = 'fixed2'
            if st:
                engine.cell_styles[(r_idx, c_idx)] = st

            border = getattr(cell, 'border', None)
            if border is not None:
                b_dict: Dict[str, Dict[str, Any]] = {}
                for side in ('top', 'bottom', 'left', 'right'):
                    side_obj = getattr(border, side, None)
                    side_style = getattr(side_obj, 'style', None) if side_obj is not None else None
                    if side_style:
                        side_entry: Dict[str, Any] = {'style': str(side_style)}
                        side_color = _extract_xlsx_rgb(getattr(side_obj, 'color', None))
                        if side_color:
                            side_entry['color'] = side_color
                        b_dict[side] = side_entry
                if b_dict:
                    meta.setdefault('cell_borders', {})[(r_idx, c_idx)] = b_dict

            comment = getattr(cell, 'comment', None)
            if comment is not None:
                meta.setdefault('comments', {})[(r_idx, c_idx)] = {
                    'text': str(getattr(comment, 'text', '') or ''),
                    'author': str(getattr(comment, 'author', '') or ''),
                }

            hl = getattr(cell, 'hyperlink', None)
            if hl is not None:
                target = getattr(hl, 'target', None) or getattr(hl, 'location', None)
                if target:
                    meta.setdefault('hyperlinks', {})[(r_idx, c_idx)] = {
                        'target': str(target),
                        'tooltip': str(getattr(hl, 'tooltip', '') or ''),
                    }

    hidden_cols: set = set()
    for col_key, dim in sheet.column_dimensions.items():
        c_min = getattr(dim, 'min', None)
        c_max = getattr(dim, 'max', None)
        if getattr(dim, 'hidden', False):
            if isinstance(c_min, int) and isinstance(c_max, int) and c_min >= 1 and c_max >= c_min:
                for c_one in range(c_min, min(c_max + 1, c_min + 256)):
                    hidden_cols.add(c_one - 1)
            else:
                try:
                    hidden_cols.add(col_letter_to_index(str(col_key)))
                except ValueError:
                    pass
        if dim.width is None:
            continue
        px = max(36, min(600, int(round(float(dim.width) * 7.5))))
        if isinstance(c_min, int) and isinstance(c_max, int) and c_min >= 1 and c_max >= c_min:
            for c_one in range(c_min, min(c_max + 1, c_min + 256)):
                meta['col_widths'][c_one - 1] = px
        else:
            try:
                c_idx = col_letter_to_index(str(col_key))
                meta['col_widths'][c_idx] = px
            except ValueError:
                pass
    if hidden_cols:
        meta['hidden_cols'] = sorted(hidden_cols)

    hidden_rows: set = set()
    for row_idx_1, dim in sheet.row_dimensions.items():
        if not isinstance(row_idx_1, int) or row_idx_1 < 1:
            continue
        if getattr(dim, 'hidden', False):
            hidden_rows.add(row_idx_1 - 1)
        if dim.height is not None:
            meta['row_heights'][row_idx_1 - 1] = max(16, min(400, int(round(float(dim.height) * 96.0 / 72.0))))
    if hidden_rows:
        meta['hidden_rows'] = sorted(hidden_rows)

    merged = [str(rng) for rng in (getattr(getattr(sheet, 'merged_cells', None), 'ranges', None) or [])]
    if merged:
        meta['merged_cells'] = merged

    af = getattr(sheet, 'auto_filter', None)
    af_ref = getattr(af, 'ref', None) if af is not None else None
    if af_ref:
        meta['auto_filter'] = str(af_ref)

    fp = sheet.freeze_panes
    if fp:
        fp_str = fp if isinstance(fp, str) else getattr(fp, 'coordinate', str(fp))
        meta['freeze_panes'] = fp_str
        pos = parse_cell_ref(fp_str)
        if pos:
            meta['frozen_row'], meta['frozen_col'] = pos
            meta['freeze_top_row'] = pos[0] >= 1

    from core.sheet_tools import read_rules, read_charts
    read_rules(sheet, engine.cell_styles, meta)
    read_charts(sheet, meta)
    return engine, meta


def _write_openpyxl_worksheet(
    ws: Any,
    engine: Any,
    eff_meta: Optional[Dict[str, Any]],
    st_mod: Any,
) -> None:
    """Write a FormulaEngine and metadata dict into an openpyxl worksheet."""
    from openpyxl.comments import Comment as OpenpyxlComment
    from openpyxl.styles import Alignment as OpenpyxlAlignment
    from openpyxl.styles import Border as OpenpyxlBorder
    from openpyxl.styles import Font as OpenpyxlFont
    from openpyxl.styles import PatternFill
    from openpyxl.styles import Side as OpenpyxlSide

    col_index_to_letter = st_mod.col_index_to_letter
    cell_to_ref = st_mod.cell_to_ref
    meta = eff_meta or {}
    raw_nf_map = meta.get('raw_number_formats') or {}

    all_coords = set(engine.raw_cells.keys()) | set(engine.cell_styles.keys()) | set(raw_nf_map.keys())
    for r, c in sorted(all_coords):
        ws_cell = ws.cell(row=r + 1, column=c + 1)
        if (r, c) in engine.raw_cells:
            raw_val = engine.raw_cells[(r, c)]
            original = meta.get("xlsx_types", {}).get((r, c))
            if original and original[0] == raw_val:
                ws_cell.value = original[1]
                ws_cell.data_type = original[2]
                ws_cell.number_format = original[3]
            elif isinstance(raw_val, str) and raw_val.startswith("'"):
                ws_cell.value = raw_val[1:]
                ws_cell.data_type = 's'
                ws_cell.quotePrefix = True
            else:
                ws_cell.value = _xlsx_value_from_raw(raw_val)
        st = engine.cell_styles.get((r, c), {})
        if st:
            bg_hex = _normalize_hex_color(st.get('bg'))
            if bg_hex:
                bg8 = 'FF' + bg_hex[1:].upper()
                ws_cell.fill = PatternFill(fill_type='solid', start_color=bg8, end_color=bg8)
            font_kwargs: Dict[str, Any] = {}
            if st.get('bold'):
                font_kwargs['bold'] = True
            if st.get('italic'):
                font_kwargs['italic'] = True
            if st.get('underline'):
                font_kwargs['underline'] = 'single'
            fg_hex = _normalize_hex_color(st.get('fg'))
            if fg_hex:
                font_kwargs['color'] = 'FF' + fg_hex[1:].upper()
            if font_kwargs:
                ws_cell.font = OpenpyxlFont(**font_kwargs)
            align_kwargs: Dict[str, Any] = {}
            if st.get('align') in ('left', 'center', 'right'):
                align_kwargs['horizontal'] = st['align']
            if st.get('wrap'):
                align_kwargs['wrap_text'] = True
            if align_kwargs:
                ws_cell.alignment = OpenpyxlAlignment(**align_kwargs)

        fmt = st.get('format')
        fmt_inferred = st.get('format_inferred')
        dp = st.get('decimal_places')
        dp_int = int(dp) if isinstance(dp, int) and dp >= 0 else None
        has_explicit_fmt = (fmt is not None and fmt != fmt_inferred) or (dp_int is not None)
        raw_nf = raw_nf_map.get((r, c))
        if has_explicit_fmt:
            if fmt == 'currency':
                dec_s = f'.{"0" * dp_int}' if (dp_int is not None and dp_int > 0) else ('' if dp_int == 0 else '.00')
                ws_cell.number_format = f'$#,##0{dec_s}'
            elif fmt == 'percent':
                dec_s = f'.{"0" * dp_int}' if (dp_int is not None and dp_int > 0) else ('' if dp_int == 0 else '.0')
                ws_cell.number_format = f'0{dec_s}%'
            elif fmt == 'fixed2':
                ws_cell.number_format = '#,##0.00'
            elif fmt == 'general':
                ws_cell.number_format = 'General'
            elif dp_int is not None:
                dec_s = f'.{"0" * dp_int}' if dp_int > 0 else ''
                ws_cell.number_format = f'#,##0{dec_s}'
        elif raw_nf:
            ws_cell.number_format = raw_nf
        elif fmt:
            if fmt == 'currency':
                ws_cell.number_format = '$#,##0.00'
            elif fmt == 'percent':
                ws_cell.number_format = '0.0%'
            elif fmt == 'fixed2':
                ws_cell.number_format = '#,##0.00'

    for (r, c), b_dict in (meta.get('cell_borders') or {}).items():
        if not isinstance(b_dict, dict):
            continue
        side_kwargs: Dict[str, Any] = {}
        for side in ('top', 'bottom', 'left', 'right'):
            spec = b_dict.get(side)
            if isinstance(spec, dict) and spec.get('style'):
                col_hex = _normalize_hex_color(spec.get('color'))
                side_kwargs[side] = OpenpyxlSide(
                    style=spec['style'],
                    color=('FF' + col_hex[1:].upper()) if col_hex else None,
                )
        if side_kwargs:
            ws.cell(row=r + 1, column=c + 1).border = OpenpyxlBorder(**side_kwargs)

    for (r, c), c_info in (meta.get('comments') or {}).items():
        if isinstance(c_info, dict):
            ws.cell(row=r + 1, column=c + 1).comment = OpenpyxlComment(
                str(c_info.get('text', '') or ''),
                str(c_info.get('author', '') or ''),
            )

    for (r, c), hl_info in (meta.get('hyperlinks') or {}).items():
        if isinstance(hl_info, dict) and hl_info.get('target'):
            ws_cell = ws.cell(row=r + 1, column=c + 1)
            ws_cell.hyperlink = str(hl_info['target'])
            if hl_info.get('tooltip') and ws_cell.hyperlink is not None:
                ws_cell.hyperlink.tooltip = str(hl_info['tooltip'])

    for c_idx, px in (meta.get('col_widths') or {}).items():
        try:
            ci = int(c_idx)
            if ci >= 0 and px:
                ws.column_dimensions[col_index_to_letter(ci)].width = round(float(px) / 7.5, 2)
        except (TypeError, ValueError):
            pass

    for ci in (meta.get('hidden_cols') or []):
        try:
            ci_int = int(ci)
            if ci_int >= 0:
                ws.column_dimensions[col_index_to_letter(ci_int)].hidden = True
        except (TypeError, ValueError):
            pass

    for r_idx, px in (meta.get('row_heights') or {}).items():
        try:
            ri = int(r_idx)
            if ri >= 0 and px:
                ws.row_dimensions[ri + 1].height = round(float(px) * 72.0 / 96.0, 1)
        except (TypeError, ValueError):
            pass

    for ri in (meta.get('hidden_rows') or []):
        try:
            ri_int = int(ri)
            if ri_int >= 0:
                ws.row_dimensions[ri_int + 1].hidden = True
        except (TypeError, ValueError):
            pass

    for rng in (meta.get('merged_cells') or []):
        try:
            ws.merge_cells(str(rng))
        except Exception:
            pass

    if meta.get('auto_filter'):
        try:
            ws.auto_filter.ref = str(meta['auto_filter'])
        except Exception:
            pass

    from core.sheet_tools import write_rules, add_chart
    from copy import deepcopy
    write_rules(ws, engine.cell_styles, meta)
    for index, spec in enumerate(meta.get("charts", [])):
        add_chart(ws, spec, index)
    for chart in meta.get("other_charts", []):
        ws.add_chart(deepcopy(chart))
    freeze_panes = meta.get('freeze_panes')
    if freeze_panes:
        ws.freeze_panes = str(freeze_panes)
    elif meta.get('frozen_row') or meta.get('frozen_col'):
        fr = max(0, int(meta.get('frozen_row') or 0))
        fc = max(0, int(meta.get('frozen_col') or 0))
        if fr > 0 or fc > 0:
            ws.freeze_panes = cell_to_ref(fr, fc)
    elif meta.get('freeze_top_row'):
        ws.freeze_panes = 'A2'


def _serialize_sheet_dict(
    name: str,
    engine: Any,
    eff_meta: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    """Serialize a single sheet's engine and metadata to a JSON-compatible dict."""
    meta = eff_meta or {}
    return {
        'type': 'spreadsheet',
        'charts': meta.get('charts', []),
        'sheet_name': str(name or meta.get('sheet_name') or 'Sheet1'),
        'cells': {f'{r},{c}': val for (r, c), val in engine.raw_cells.items()},
        'col_widths': meta.get('col_widths') or {},
        'row_heights': meta.get('row_heights') or {},
        'styles': {f'{r},{c}': dict(s) for (r, c), s in engine.cell_styles.items()},
        'freeze_top_row': bool(meta.get('freeze_top_row', False)),
        'frozen_row': max(0, int(meta.get('frozen_row') or 0)),
        'frozen_col': max(0, int(meta.get('frozen_col') or 0)),
        'freeze_panes': meta.get('freeze_panes'),
        'default_wrap': bool(meta.get('default_wrap', False)),
    }


def _deserialize_sheet_dict(
    data: Dict[str, Any],
    st_mod: Any,
) -> Tuple[str, Any, Dict[str, Any]]:
    """Deserialize a single-sheet JSON dict into (sheet_name, FormulaEngine, meta)."""
    engine = st_mod.FormulaEngine()
    sheet_name = str(data.get('sheet_name') or 'Sheet1')
    meta = _default_sheet_meta(sheet_name)

    for k, val in (data.get('cells') or {}).items():
        r_s, c_s = str(k).split(',')
        engine.set_cell(int(r_s), int(c_s), val)
    for k, s in (data.get('styles') or {}).items():
        r_s, c_s = str(k).split(',')
        engine.cell_styles[(int(r_s), int(c_s))] = dict(s)

    meta['col_widths'] = {int(k): v for k, v in (data.get('col_widths') or {}).items()}
    meta['row_heights'] = {int(k): v for k, v in (data.get('row_heights') or {}).items()}
    meta['freeze_top_row'] = bool(data.get('freeze_top_row', False))
    meta['frozen_row'] = max(0, int(data.get('frozen_row') or (1 if meta['freeze_top_row'] else 0)))
    meta['frozen_col'] = max(0, int(data.get('frozen_col') or 0))
    if data.get('freeze_panes'):
        meta['freeze_panes'] = str(data.get('freeze_panes'))
    elif meta['frozen_row'] > 0 or meta['frozen_col'] > 0:
        meta['freeze_panes'] = st_mod.cell_to_ref(meta['frozen_row'], meta['frozen_col'])
    meta['default_wrap'] = bool(data.get('default_wrap', False))
    meta['charts'] = data.get('charts', [])
    return sheet_name, engine, meta


def _link_and_recalculate_workbook(sheets: List[Tuple[str, Any, Dict[str, Any]]]) -> None:
    """Attach case-insensitive cross-sheet workbook context and recalculate all sheets."""
    sheet_map = {name.strip().lower(): eng for name, eng, _ in sheets}
    shared_stack: set = set()
    for _, eng, _ in sheets:
        eng.set_workbook_context(
            lambda n, m=sheet_map: m.get(str(n or '').strip().lower()),
            shared_stack,
        )
    shared_stack.clear()
    try:
        for _, eng, _ in sheets:
            eng.recalculate_all()
    finally:
        shared_stack.clear()


def _extract_vba_archive_bytes(wb: Any) -> Optional[bytes]:
    """Serialize an openpyxl workbook's vba_archive into immutable zip bytes."""
    vba_arch = getattr(wb, 'vba_archive', None)
    if vba_arch is None:
        return None
    try:
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item_name in vba_arch.namelist():
                zout.writestr(item_name, vba_arch.read(item_name))
        return buf.getvalue()
    except Exception:
        return None


def load_workbook_to_engines(
    filepath: str,
) -> Tuple[List[Tuple[str, Any, Dict[str, Any]]], int]:
    """Load .xlsx/.xlsm/.csv/.tsv/.mdsheet into a list of (sheet_name, FormulaEngine, meta) and active index."""
    if not filepath or not os.path.isfile(filepath):
        raise FileNotFoundError(f'Spreadsheet file not found: {filepath}')

    st_mod = _st_module()
    FormulaEngine = st_mod.FormulaEngine
    OPENPYXL_AVAILABLE = st_mod.OPENPYXL_AVAILABLE

    ext = os.path.splitext(filepath)[1].lower()

    if ext == '.xls':
        raise ValueError("Legacy binary .xls format is not supported; save as .xlsx or .csv.")

    sheets: List[Tuple[str, Any, Dict[str, Any]]] = []
    active_index = 0

    if ext in ('.xlsx', '.xlsm'):
        if not OPENPYXL_AVAILABLE:
            raise RuntimeError('openpyxl is required to load Excel spreadsheets.')
        import openpyxl

        keep_vba = (ext == '.xlsm')
        wb = openpyxl.load_workbook(filepath, data_only=False, keep_vba=keep_vba)
        try:
            vba_bytes = _extract_vba_archive_bytes(wb) if keep_vba else None
            if not wb.worksheets:
                meta = _default_sheet_meta('Sheet1')
                if keep_vba:
                    meta['_preserve_vba'] = True
                    meta['_source_path'] = filepath
                    if vba_bytes:
                        meta['_vba_archive_bytes'] = vba_bytes
                sheets = [('Sheet1', FormulaEngine(), meta)]
                active_index = 0
            else:
                for ws in wb.worksheets:
                    eng, meta = _read_openpyxl_worksheet(ws, st_mod)
                    if keep_vba:
                        meta['_preserve_vba'] = True
                        meta['_source_path'] = filepath
                        if vba_bytes:
                            meta['_vba_archive_bytes'] = vba_bytes
                    sheets.append((meta.get('sheet_name') or 'Sheet1', eng, meta))
                try:
                    active_index = wb.worksheets.index(wb.active) if wb.active in wb.worksheets else 0
                except Exception:
                    active_index = 0
                active_index = max(0, min(len(sheets) - 1, active_index))
        finally:
            vba_arch = getattr(wb, 'vba_archive', None)
            if vba_arch is not None:
                try:
                    vba_arch.close()
                except Exception:
                    pass
            wb.close()

        _link_and_recalculate_workbook(sheets)
        return sheets, active_index

    if ext in ('.csv', '.tsv'):
        delim = '\t' if ext == '.tsv' else ','
        sheet_name = os.path.splitext(os.path.basename(filepath))[0][:31] or 'Sheet1'
        meta = _default_sheet_meta(sheet_name)
        engine = FormulaEngine()
        with open(filepath, 'r', encoding='utf-8-sig', errors='replace') as f:
            reader = csv.reader(f, delimiter=delim)
            for r_idx, row in enumerate(reader):
                for c_idx, val in enumerate(row):
                    if val != '':
                        engine.set_cell(r_idx, c_idx, val)
        sheets = [(sheet_name, engine, meta)]
        _link_and_recalculate_workbook(sheets)
        return sheets, 0

    if ext == '.mdsheet':
        with open(filepath, 'r', encoding='utf-8', errors='replace') as f:
            content = f.read()
        stripped = content.strip()
        if stripped.startswith('{'):
            try:
                data = json.loads(content)
            except json.JSONDecodeError:
                data = None
            if isinstance(data, dict):
                if data.get('type') == 'workbook' and isinstance(data.get('sheets'), list) and data['sheets']:
                    sheets = [
                        _deserialize_sheet_dict(item, st_mod)
                        for item in data['sheets']
                        if isinstance(item, dict)
                    ]
                    if not sheets:
                        sheets = [('Sheet1', FormulaEngine(), _default_sheet_meta('Sheet1'))]
                    try:
                        raw_act = int(data.get('active_sheet') or 0)
                    except (TypeError, ValueError):
                        raw_act = 0
                    active_index = max(0, min(len(sheets) - 1, raw_act))
                    _link_and_recalculate_workbook(sheets)
                    return sheets, active_index
                if data.get('type') == 'spreadsheet':
                    sheet_name, engine, meta = _deserialize_sheet_dict(data, st_mod)
                    sheets = [(sheet_name, engine, meta)]
                    _link_and_recalculate_workbook(sheets)
                    return sheets, 0

        engine = FormulaEngine()
        meta = _default_sheet_meta('Sheet1')
        # Markdown pipe table fallback
        lines = [ln for ln in stripped.splitlines() if ln.strip()]
        if lines and '|' in lines[0]:
            r_out = 0
            for idx, ln in enumerate(lines):
                if idx == 1 and _is_md_pipe_sep(ln):
                    continue
                if '|' not in ln:
                    continue
                for c_idx, val in enumerate(_split_md_pipe_row(ln)):
                    if val != '':
                        engine.set_cell(r_out, c_idx, val)
                r_out += 1
            sheets = [(meta.get('sheet_name') or 'Sheet1', engine, meta)]
            _link_and_recalculate_workbook(sheets)
            return sheets, 0

        # CSV/TSV fallback inside .mdsheet
        delim = '\t' if '\t' in content and content.count('\t') >= content.count(',') else ','
        for r_idx, row in enumerate(csv.reader(io.StringIO(content), delimiter=delim)):
            for c_idx, val in enumerate(row):
                if val != '':
                    engine.set_cell(r_idx, c_idx, val)
        sheets = [(meta.get('sheet_name') or 'Sheet1', engine, meta)]
        _link_and_recalculate_workbook(sheets)
        return sheets, 0

    raise ValueError(f'Unsupported spreadsheet extension: {ext}')


def save_workbook_to_spreadsheet(
    sheets: List[Tuple[str, Any, Dict[str, Any]]],
    filepath: str,
    active_index: int = 0,
) -> bool:
    """Save one or more (sheet_name, FormulaEngine, meta) sheets to .xlsx, .csv, .tsv, or .mdsheet."""
    if not sheets:
        return False

    st_mod = _st_module()
    OPENPYXL_AVAILABLE = st_mod.OPENPYXL_AVAILABLE
    act_idx = max(0, min(len(sheets) - 1, int(active_index or 0)))
    ext = os.path.splitext(filepath)[1].lower()

    if ext in ('.xlsx', '.xlsm'):
        if not OPENPYXL_AVAILABLE:
            raise RuntimeError('openpyxl is required to save Excel spreadsheets.')
        import openpyxl

        vba_bytes: Optional[bytes] = None
        preserve_vba = (ext == '.xlsm') or any(bool((m or {}).get('_preserve_vba')) for _, _, m in sheets)
        if ext == '.xlsm' and preserve_vba:
            source_path: Optional[str] = None
            for _, _, m in sheets:
                if not m:
                    continue
                if vba_bytes is None and m.get('_vba_archive_bytes'):
                    vba_bytes = m.get('_vba_archive_bytes')
                if source_path is None and m.get('_source_path'):
                    source_path = m.get('_source_path')
            if vba_bytes is None:
                for cand in (filepath, source_path):
                    if cand and os.path.isfile(cand) and os.path.getsize(cand) > 0:
                        src_wb = None
                        try:
                            src_wb = openpyxl.load_workbook(cand, data_only=False, keep_vba=True)
                            vba_bytes = _extract_vba_archive_bytes(src_wb)
                            if vba_bytes:
                                break
                        except Exception:
                            vba_bytes = None
                        finally:
                            if src_wb is not None:
                                vba_arch = getattr(src_wb, 'vba_archive', None)
                                if vba_arch is not None:
                                    try:
                                        vba_arch.close()
                                    except Exception:
                                        pass
                                try:
                                    src_wb.close()
                                except Exception:
                                    pass

        wb = openpyxl.Workbook()
        used_titles: set = set()
        for idx, (name, engine, meta) in enumerate(sheets):
            eff_meta = meta or {}
            raw_title = name or eff_meta.get('sheet_name') or f'Sheet{idx + 1}'
            title = _sanitize_xlsx_sheet_title(raw_title, used_titles)
            if idx == 0:
                ws = wb.active
                ws.title = title
            else:
                ws = wb.create_sheet(title=title)
            _write_openpyxl_worksheet(ws, engine, eff_meta, st_mod)

        wb.active = act_idx
        if ext == '.xlsm' and vba_bytes:
            wb.vba_archive = zipfile.ZipFile(io.BytesIO(vba_bytes), 'r')
        try:
            wb.save(filepath)
        finally:
            vba_arch = getattr(wb, 'vba_archive', None)
            if vba_arch is not None:
                try:
                    vba_arch.close()
                except Exception:
                    pass
                wb.vba_archive = None
        return True

    if ext in ('.csv', '.tsv'):
        delim = '\t' if ext == '.tsv' else ','
        _, engine, _ = sheets[act_idx]
        populated = list(engine.raw_cells.keys())
        max_r = max((r for r, _ in populated), default=0)
        max_c = max((c for _, c in populated), default=0)
        with open(filepath, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f, delimiter=delim)
            for r in range(max_r + 1):
                writer.writerow([engine.get_raw(r, c) for c in range(max_c + 1)])
        return True

    if ext == '.mdsheet':
        if len(sheets) == 1:
            name, eng, meta = sheets[0]
            data: Dict[str, Any] = _serialize_sheet_dict(name, eng, meta)
        else:
            data = {
                'type': 'workbook',
                'active_sheet': act_idx,
                'sheets': [_serialize_sheet_dict(name, eng, meta) for name, eng, meta in sheets],
            }
        with open(filepath, 'w', encoding='utf-8') as f:
            f.write(json.dumps(data, indent=2))
        return True

    return False


def load_spreadsheet_to_engine(filepath: str) -> Tuple[Any, Dict[str, Any]]:
    """Load .xlsx/.xls/.csv/.tsv/.mdsheet into the active FormulaEngine and metadata dict."""
    sheets, active_index = load_workbook_to_engines(filepath)
    _, engine, meta = sheets[active_index]
    return engine, meta


def save_engine_to_spreadsheet(
    engine: Any,
    filepath: str,
    meta: Optional[Dict[str, Any]] = None,
) -> bool:
    """Save FormulaEngine and metadata to .xlsx, .csv, .tsv, or .mdsheet."""
    eff_meta = meta or {}
    sheet_name = str(eff_meta.get('sheet_name') or 'Sheet1')
    return save_workbook_to_spreadsheet([(sheet_name, engine, eff_meta)], filepath, active_index=0)


def engine_to_markdown_table(
    engine: Any,
    max_rows: int = 200,
    max_cols: int = 26,
) -> str:
    """Render evaluated FormulaEngine cells as a formatted Markdown pipe table."""
    if not engine or not getattr(engine, 'raw_cells', None):
        return ''
    if not engine.computed_values and engine.raw_cells:
        engine.recalculate_all()

    min_r, min_c, max_r, max_c = engine.get_bounding_box()
    end_r = min(max_r, min_r + max(0, max_rows - 1))
    end_c = min(max_c, min_c + max(0, max_cols - 1))

    rows_text: List[List[str]] = []
    for r in range(min_r, end_r + 1):
        row_cells: List[str] = []
        for c in range(min_c, end_c + 1):
            val = engine.get_value(r, c)
            st = engine.cell_styles.get((r, c))
            cell_str = _format_cell_display(val, st).replace('\n', ' ').replace('|', r'\|').strip()
            row_cells.append(cell_str)
        rows_text.append(row_cells)

    if not rows_text:
        return ''

    num_cols = end_c - min_c + 1
    col_widths = [
        max(3, max(len(row[c]) for row in rows_text))
        for c in range(num_cols)
    ]

    lines: List[str] = []
    for r_idx, row in enumerate(rows_text):
        padded = [row[c].ljust(col_widths[c]) for c in range(num_cols)]
        lines.append('| ' + ' | '.join(padded) + ' |')
        if r_idx == 0:
            seps = ['-' * col_widths[c] for c in range(num_cols)]
            lines.append('| ' + ' | '.join(seps) + ' |')
    return '\n'.join(lines)
