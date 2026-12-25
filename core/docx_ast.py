"""Headless DOCX <-> ProseMirror JSON AST converter with comments, tracked changes, tables, and page setup."""

import base64
import copy
import io
import json
import os
import posixpath
import re
import tempfile
import zipfile
from typing import Any, Dict, List, Optional, Tuple

from lxml import etree

try:
    from docx import Document as DocxDocument
    from docx.enum.section import WD_ORIENT, WD_SECTION
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import nsdecls, qn
    from docx.shared import Cm, Inches, Pt, RGBColor, Twips
    DOCX_AVAILABLE = True
except ImportError:
    DocxDocument = None  # type: ignore
    DOCX_AVAILABLE = False

import comments_manager


# ---------------------------------------------------------------------------
# Constants & Page Geometry
# ---------------------------------------------------------------------------

DEFAULT_PAGE_SETUP: Dict[str, Any] = {
    'page_size': 'Letter',
    'orientation': 'portrait',
    'margin': 'Normal',
    'header_text': '',
    'footer_text': '',
    'show_page_numbers': True,
    'columns': 1,
    'different_first_page': False,
    'margin_left_in': None,
    'margin_right_in': None,
    'margin_top_in': None,
    'margin_bottom_in': None,
}

PAGE_DIMENSIONS: Dict[str, Tuple[float, float]] = {
    'Letter': (8.5, 11.0),
    'A4': (8.27, 11.69),
    'Legal': (8.5, 14.0),
    'Executive': (7.25, 10.5),
    'Narrow': (7.0, 11.0),
    'Wide': (10.0, 11.0),
}

MARGIN_INCHES: Dict[str, float] = {
    'Normal': 1.0,
    'Narrow': 0.5,
    'Wide': 1.5,
}

_PAGE_SIZE_CANON = {k.lower(): k for k in PAGE_DIMENSIONS}
_MARGIN_CANON = {k.lower(): k for k in MARGIN_INCHES}

VALID_TABLE_STYLES = ('modern', 'word-grid', 'apa', 'striped', 'accent-header')

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
V_NS = 'urn:schemas-microsoft-com:vml'
MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml'
W15_NS = 'http://schemas.microsoft.com/office/word/2012/wordml'
XML_NS = 'http://www.w3.org/XML/1998/namespace'
CP_NS = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'
DC_NS = 'http://purl.org/dc/elements/1.1/'

_TWIPS_PER_INCH = 1440.0
_EMU_PER_PX = 9525.0

_MONO_FONTS = {
    'consolas', 'courier new', 'courier', 'monaco', 'menlo',
    'cascadia mono', 'cascadia code', 'fira code', 'jetbrains mono',
    'lucida console', 'dejavu sans mono',
}

_HIGHLIGHT_TO_HEX = {
    'yellow': '#fef08a',
    'green': '#bbf7d0',
    'cyan': '#a5f3fc',
    'magenta': '#f5d0fe',
    'blue': '#bfdbfe',
    'red': '#fecaca',
    'darkblue': '#93c5fd',
    'darkcyan': '#67e8f9',
    'darkgreen': '#86efac',
    'darkmagenta': '#e879f9',
    'darkred': '#fca5a5',
    'darkyellow': '#fde047',
    'darkgray': '#d1d5db',
    'lightgray': '#e5e7eb',
    'black': '#334155',
}

_MIME_BY_EXT = {
    '.png': 'image/png',
    '.jpg': 'image/jpeg',
    '.jpeg': 'image/jpeg',
    '.gif': 'image/gif',
    '.bmp': 'image/bmp',
    '.webp': 'image/webp',
    '.svg': 'image/svg+xml',
    '.tif': 'image/tiff',
    '.tiff': 'image/tiff',
}

_ORDERED_NUM_FMTS = {
    'decimal', 'lowerletter', 'upperletter', 'lowerroman',
    'upperroman', 'decimalzero', 'ordinal', 'cardinaltext',
    'ordinaltext', 'chineseCounting', 'ideographDigital',
}


def _wtag(local: str) -> str:
    return f'{{{W_NS}}}{local}'


def _normalize_hex(val: Optional[str]) -> Optional[str]:
    if not val or not isinstance(val, str):
        return None
    s = val.strip()
    rgb_m = re.fullmatch(
        r'rgba?\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})(?:\s*,\s*[0-9.]+)?\s*\)',
        s,
        re.IGNORECASE,
    )
    if rgb_m:
        r = max(0, min(255, int(rgb_m.group(1))))
        g = max(0, min(255, int(rgb_m.group(2))))
        b = max(0, min(255, int(rgb_m.group(3))))
        return f'#{r:02x}{g:02x}{b:02x}'
    if not s.startswith('#'):
        s = '#' + s
    m = re.fullmatch(r'#([0-9a-fA-F]{3}|[0-9a-fA-F]{6})', s)
    if not m:
        return None
    h = m.group(1).lower()
    if len(h) == 3:
        h = ''.join(ch * 2 for ch in h)
    return f'#{h}'


_SHAPE_DEFAULTS: Dict[str, Tuple[int, int]] = {
    'hline': (480, 18),
    'vline': (20, 140),
    'arrow': (240, 24),
    'rect': (260, 90),
    'roundRect': (260, 90),
    'ellipse': (140, 100),
}


def normalize_shape_attrs(raw: Optional[dict]) -> Dict[str, Any]:
    """Normalize ShapeBlock attributes across DOCX, Markdown, and ProseMirror ASTs."""
    src = raw if isinstance(raw, dict) else {}
    stype = str(src.get('shapeType') or 'hline').strip()
    if stype not in _SHAPE_DEFAULTS:
        stype = 'hline'
    def_w, def_h = _SHAPE_DEFAULTS[stype]

    raw_w = _safe_int(src.get('width'), def_w) or def_w
    raw_h = _safe_int(src.get('height'), def_h) or def_h
    w = max(16, min(1200, raw_w))
    h = max(12, min(900, raw_h))

    sw = max(1, min(12, _safe_int(src.get('strokeWidth'), 2) or 2))
    sstyle = str(src.get('strokeStyle') or 'solid').strip().lower()
    if sstyle not in ('solid', 'dashed', 'dotted', 'double'):
        sstyle = 'solid'

    scolor_raw = str(src.get('strokeColor') or 'currentColor').strip()
    scolor = _normalize_hex(scolor_raw) or 'currentColor'

    fcolor_raw = str(src.get('fillColor') or 'none').strip()
    fcolor = 'none' if fcolor_raw.lower() in ('', 'none', 'transparent') else (_normalize_hex(fcolor_raw) or 'none')

    align = str(src.get('align') or 'center').strip().lower()
    if align not in ('left', 'center', 'right'):
        align = 'center'

    wrap = str(src.get('wrap') or 'block').strip().lower()
    if wrap not in ('block', 'left', 'right'):
        wrap = 'block'

    rotation = (_safe_int(src.get('rotation'), 0) or 0) % 360

    label = str(src.get('label') or '').strip()

    return {
        'shapeType': stype,
        'width': w,
        'height': h,
        'strokeColor': scolor,
        'strokeWidth': sw,
        'strokeStyle': sstyle,
        'fillColor': fcolor,
        'align': align,
        'wrap': wrap,
        'rotation': rotation,
        'label': label,
    }


def _normalize_table_style(val: Any) -> str:
    if isinstance(val, str):
        s = val.strip().lower()
        if s in VALID_TABLE_STYLES:
            return s
    return 'modern'


def _hex_luma(hex_str: Optional[str]) -> float:
    norm = _normalize_hex(hex_str)
    if not norm:
        return 255.0
    h = norm[1:]
    r = int(h[0:2], 16)
    g = int(h[2:4], 16)
    b = int(h[4:6], 16)
    return 0.299 * r + 0.587 * g + 0.114 * b


def _blend_hex_with_white(hex_str: str, white_ratio: float) -> str:
    norm = _normalize_hex(hex_str) or '#5b21b6'
    h = norm[1:]
    r = int(h[0:2], 16)
    g = int(h[2:4], 16)
    b = int(h[4:6], 16)
    wr = max(0.0, min(1.0, float(white_ratio)))
    nr = int(round(r * (1.0 - wr) + 255.0 * wr))
    ng = int(round(g * (1.0 - wr) + 255.0 * wr))
    nb = int(round(b * (1.0 - wr) + 255.0 * wr))
    return f'{nr:02X}{ng:02X}{nb:02X}'


def _is_bool_prop_on(el: Optional[etree._Element]) -> bool:
    if el is None:
        return False
    val = el.get(_wtag('val'))
    if val is None:
        return True
    return val.strip().lower() not in ('0', 'false', 'off', 'no')


def _safe_int(val: Optional[str], default: Optional[int] = None) -> Optional[int]:
    if val is None:
        return default
    try:
        return int(float(val))
    except (ValueError, TypeError):
        return default


# ---------------------------------------------------------------------------
# DOCX -> ProseMirror Helpers
# ---------------------------------------------------------------------------

def _build_cid_to_thread_id(
    zf: zipfile.ZipFile,
    names: set,
    parser: etree.XMLParser,
    doc_root: Optional[etree._Element],
) -> Dict[str, str]:
    """Map every Word numeric comment w:id to canonical root thread ID ('c1', 'c2', ...)."""
    if 'word/comments.xml' not in names:
        return {}
    try:
        comments_root = etree.fromstring(zf.read('word/comments.xml'), parser)
    except Exception:
        return {}

    ext_by_para: Dict[str, Tuple[Optional[str], bool]] = {}
    if 'word/commentsExtended.xml' in names:
        try:
            ext_root = etree.fromstring(zf.read('word/commentsExtended.xml'), parser)
            for ns in dict.fromkeys((W15_NS, comments_manager.W15_NS)):
                for ex in ext_root.findall(f'.//{{{ns}}}commentEx'):
                    pid = ex.get(f'{{{ns}}}paraId')
                    if pid:
                        ext_by_para[pid] = (
                            ex.get(f'{{{ns}}}paraIdParent'),
                            ex.get(f'{{{ns}}}done', '0') in ('1', 'true', 'True'),
                        )
        except Exception:
            pass

    doc_order_map: Dict[str, int] = {}
    if doc_root is not None:
        _, _, _, doc_order_map = comments_manager._walk_document_xml(doc_root)

    raw_comments: Dict[str, dict] = {}
    para_id_to_cid: Dict[str, str] = {}
    cid_para_ids: Dict[str, List[str]] = {}
    xml_order: List[str] = []

    for xml_idx, c_el in enumerate(comments_root.findall(f'.//{_wtag("comment")}')):
        cid = c_el.get(_wtag('id'))
        if cid is None:
            continue
        p_ids: List[str] = []
        for p_el in c_el.findall(_wtag('p')):
            pid = p_el.get(f'{{{W14_NS}}}paraId')
            if pid:
                para_id_to_cid[pid] = cid
                p_ids.append(pid)
        raw_comments[cid] = {'xml_idx': xml_idx}
        cid_para_ids[cid] = p_ids
        xml_order.append(cid)

    if not raw_comments:
        return {}

    def _find_parent_pid(cid: str) -> Optional[str]:
        for pid in reversed(cid_para_ids.get(cid, [])):
            if pid in ext_by_para:
                return ext_by_para[pid][0]
        return None

    def _resolve_root(cid: str) -> str:
        cur = cid
        visited = {cur}
        while True:
            parent_pid = _find_parent_pid(cur)
            if not parent_pid:
                break
            parent_cid = para_id_to_cid.get(parent_pid)
            if not parent_cid or parent_cid in visited or parent_cid not in raw_comments:
                break
            visited.add(parent_cid)
            cur = parent_cid
        return cur

    grouped: Dict[str, List[str]] = {}
    for cid in xml_order:
        rc = _resolve_root(cid)
        grouped.setdefault(rc, []).append(cid)

    ordered_roots = sorted(
        grouped.keys(),
        key=lambda rc: (
            doc_order_map.get(rc, 10**9),
            raw_comments[rc]['xml_idx'],
        ),
    )

    cid_to_thread: Dict[str, str] = {}
    for t_idx, rc in enumerate(ordered_roots, start=1):
        tid = f'c{t_idx}'
        for cid in grouped[rc]:
            cid_to_thread[cid] = tid
    return cid_to_thread


def _parse_rels(zf: zipfile.ZipFile, names: set, parser: etree.XMLParser) -> Dict[str, Dict[str, str]]:
    rels: Dict[str, Dict[str, str]] = {}
    rel_path = 'word/_rels/document.xml.rels'
    if rel_path not in names:
        return rels
    try:
        root = etree.fromstring(zf.read(rel_path), parser)
        for el in root.findall(f'{{{REL_NS}}}Relationship'):
            rid = el.get('Id')
            if rid:
                rels[rid] = {
                    'target': el.get('Target') or '',
                    'type': el.get('Type') or '',
                    'target_mode': el.get('TargetMode') or '',
                }
    except Exception:
        pass
    return rels


def _parse_styles(zf: zipfile.ZipFile, names: set, parser: etree.XMLParser) -> Dict[str, str]:
    """Return mapping of styleId -> lowercased style name."""
    styles: Dict[str, str] = {}
    if 'word/styles.xml' not in names:
        return styles
    try:
        root = etree.fromstring(zf.read('word/styles.xml'), parser)
        for st in root.findall(_wtag('style')):
            sid = st.get(_wtag('styleId'))
            name_el = st.find(_wtag('name'))
            sname = (name_el.get(_wtag('val')) if name_el is not None else '') or ''
            if sid:
                styles[sid] = (sname or sid).strip().lower()
    except Exception:
        pass
    return styles


def _parse_style_num_prs(zf: zipfile.ZipFile, names: set, parser: etree.XMLParser) -> Dict[str, Tuple[str, int]]:
    """Return mapping of styleId -> (numId, ilvl) for paragraph styles carrying <w:numPr>."""
    style_nums: Dict[str, Tuple[str, int]] = {}
    if 'word/styles.xml' not in names:
        return style_nums
    try:
        root = etree.fromstring(zf.read('word/styles.xml'), parser)
        based_on: Dict[str, str] = {}
        for st in root.findall(_wtag('style')):
            sid = st.get(_wtag('styleId'))
            if not sid:
                continue
            bo_el = st.find(_wtag('basedOn'))
            if bo_el is not None:
                bo_val = bo_el.get(_wtag('val'))
                if bo_val:
                    based_on[sid] = bo_val
            ppr = st.find(_wtag('pPr'))
            if ppr is not None:
                num_pr = ppr.find(_wtag('numPr'))
                if num_pr is not None:
                    nid_el = num_pr.find(_wtag('numId'))
                    ilvl_el = num_pr.find(_wtag('ilvl'))
                    nid = nid_el.get(_wtag('val')) if nid_el is not None else None
                    if nid and nid != '0':
                        ilvl = _safe_int(ilvl_el.get(_wtag('val')) if ilvl_el is not None else None, 0) or 0
                        style_nums[sid] = (nid, ilvl)
        # Resolve one-hop/multi-hop basedOn inheritance when child style omits numPr
        for sid in list(based_on.keys()):
            if sid in style_nums:
                continue
            cur = based_on.get(sid)
            seen = {sid}
            while cur and cur not in seen:
                if cur in style_nums:
                    style_nums[sid] = style_nums[cur]
                    break
                seen.add(cur)
                cur = based_on.get(cur)
    except Exception:
        pass
    return style_nums


def _parse_numbering(zf: zipfile.ZipFile, names: set, parser: etree.XMLParser) -> Dict[str, Dict[int, str]]:
    """Return mapping of numId -> {ilvl: 'orderedList' | 'bulletList'}."""
    result: Dict[str, Dict[int, str]] = {}
    if 'word/numbering.xml' not in names:
        return result
    try:
        root = etree.fromstring(zf.read('word/numbering.xml'), parser)
    except Exception:
        return result

    abstract_lvls: Dict[str, Dict[int, str]] = {}
    for ab in root.findall(_wtag('abstractNum')):
        ab_id = ab.get(_wtag('abstractNumId'))
        if ab_id is None:
            continue
        lvl_map: Dict[int, str] = {}
        for lvl in ab.findall(_wtag('lvl')):
            ilvl = _safe_int(lvl.get(_wtag('ilvl')), 0) or 0
            fmt_el = lvl.find(_wtag('numFmt'))
            fmt_val = (fmt_el.get(_wtag('val')) if fmt_el is not None else 'bullet') or 'bullet'
            list_type = 'orderedList' if fmt_val.strip().lower() in _ORDERED_NUM_FMTS else 'bulletList'
            lvl_map[ilvl] = list_type
        abstract_lvls[ab_id] = lvl_map

    for num in root.findall(_wtag('num')):
        num_id = num.get(_wtag('numId'))
        if num_id is None:
            continue
        ab_ref = num.find(_wtag('abstractNumId'))
        ab_id = ab_ref.get(_wtag('val')) if ab_ref is not None else None
        lvl_map = dict(abstract_lvls.get(ab_id or '', {}))
        for ov in num.findall(_wtag('lvlOverride')):
            ilvl = _safe_int(ov.get(_wtag('ilvl')), 0) or 0
            lvl = ov.find(_wtag('lvl'))
            if lvl is not None:
                fmt_el = lvl.find(_wtag('numFmt'))
                if fmt_el is not None:
                    fmt_val = fmt_el.get(_wtag('val')) or 'bullet'
                    lvl_map[ilvl] = 'orderedList' if fmt_val.strip().lower() in _ORDERED_NUM_FMTS else 'bulletList'
        result[num_id] = lvl_map
    return result


def _detect_page_size(w_in: float, h_in: float) -> str:
    short_in, long_in = min(w_in, h_in), max(w_in, h_in)
    best_name = 'Letter'
    best_dist = 999.0
    for name, (pw, ph) in PAGE_DIMENSIONS.items():
        ps, pl = min(pw, ph), max(pw, ph)
        dist = abs(short_in - ps) + abs(long_in - pl)
        if dist < best_dist:
            best_dist = dist
            best_name = name
    return best_name if best_dist <= 0.4 else 'Letter'


def _detect_margin_name(margin_in: float) -> str:
    if margin_in < 0.72:
        return 'Narrow'
    if margin_in >= 1.25:
        return 'Wide'
    return 'Normal'


def _extract_sectpr_orientation(sect_pr: Optional[etree._Element]) -> Optional[str]:
    if sect_pr is None:
        return None
    pg_sz = sect_pr.find(_wtag('pgSz'))
    if pg_sz is None:
        return None
    orient = (pg_sz.get(_wtag('orient')) or '').strip().lower()
    if orient in ('portrait', 'landscape'):
        return orient
    w = _safe_int(pg_sz.get(_wtag('w')))
    h = _safe_int(pg_sz.get(_wtag('h')))
    if w and h:
        return 'landscape' if w > h else 'portrait'
    return None


def _extract_sectpr_columns(sect_pr: Optional[etree._Element]) -> int:
    if sect_pr is None:
        return 1
    cols_el = sect_pr.find(_wtag('cols'))
    if cols_el is None:
        return 1
    num = _safe_int(cols_el.get(_wtag('num')), 1)
    if num is None:
        return 1
    return max(1, min(3, num))


def _extract_hf_text_and_page_flag(xml_bytes: bytes, parser: etree.XMLParser) -> Tuple[str, bool]:
    """Extract clean header/footer text (excluding PAGE/NUMPAGES field artifacts) and detect PAGE field."""
    try:
        root = etree.fromstring(xml_bytes, parser)
    except Exception:
        return '', False

    has_page_field = False
    para_texts: List[str] = []

    for p_el in root.findall(f'.//{_wtag("p")}'):
        chunks: List[str] = []
        in_field = False
        in_page_num_result = False
        field_instr_buf = ''

        for el in p_el.iter():
            tag = el.tag
            if tag == _wtag('fldSimple'):
                instr = (el.get(_wtag('instr')) or '').upper()
                if 'PAGE' in instr:
                    has_page_field = True
            elif tag == _wtag('fldChar'):
                ftype = (el.get(_wtag('fldCharType')) or '').lower()
                if ftype == 'begin':
                    in_field = True
                    in_page_num_result = False
                    field_instr_buf = ''
                elif ftype == 'separate':
                    if 'PAGE' in field_instr_buf.upper():
                        has_page_field = True
                        in_page_num_result = True
                elif ftype == 'end':
                    in_field = False
                    in_page_num_result = False
                    field_instr_buf = ''
            elif tag == _wtag('instrText'):
                txt = el.text or ''
                field_instr_buf += txt
                if 'PAGE' in txt.upper():
                    has_page_field = True
            elif tag == _wtag('t'):
                if not in_page_num_result:
                    chunks.append(el.text or '')
            elif tag == _wtag('tab'):
                if not in_page_num_result:
                    chunks.append(' ')

        line = ''.join(chunks).strip()
        # Clean leftover "Page  of " scaffolding when PAGE/NUMPAGES fields were stripped
        if has_page_field and re.fullmatch(r'(?:page|p\.?)?\s*(?:of\s*)?', line, re.IGNORECASE):
            line = ''
        if line:
            para_texts.append(line)

    text = ' '.join(para_texts).strip()
    if has_page_field and text:
        text = re.sub(
            r'(?:\s*\|\s*(?:(?:page|p\.?)?\s*(?:of\s*)?)?|(?:^|\s)\b(?:(?:page|p\.?)\s*(?:of\s*)?|of\s*))$',
            '',
            text,
            flags=re.IGNORECASE,
        ).strip()
    return text, has_page_field


def _collect_body_sect_prs(body: Optional[etree._Element]) -> List[etree._Element]:
    """Collect every <w:sectPr> element in <w:body> in section order."""
    if body is None:
        return []
    prs: List[etree._Element] = []
    for child in body:
        if child.tag == _wtag('p'):
            ppr = child.find(_wtag('pPr'))
            if ppr is not None:
                sp = ppr.find(_wtag('sectPr'))
                if sp is not None:
                    prs.append(sp)
        elif child.tag == _wtag('sectPr'):
            prs.append(child)
    return prs


def _collect_body_sect_orients(body: Optional[etree._Element]) -> List[Optional[str]]:
    """Collect orientations for every <w:sectPr> in <w:body> in section order."""
    return [_extract_sectpr_orientation(sp) for sp in _collect_body_sect_prs(body)]


def _collect_body_sect_cols(body: Optional[etree._Element]) -> List[int]:
    """Collect clamped column counts (1..3) for every <w:sectPr> in <w:body> in section order."""
    return [_extract_sectpr_columns(sp) for sp in _collect_body_sect_prs(body)]


def _parse_page_setup(
    zf: zipfile.ZipFile,
    names: set,
    parser: etree.XMLParser,
    body: Optional[etree._Element],
    rels: Dict[str, Dict[str, str]],
) -> Dict[str, Any]:
    setup = copy.deepcopy(DEFAULT_PAGE_SETUP)
    sect_pr = body.find(_wtag('sectPr')) if body is not None else None
    all_sect_prs = _collect_body_sect_prs(body)
    all_orients = [_extract_sectpr_orientation(sp) for sp in all_sect_prs]
    all_cols = [_extract_sectpr_columns(sp) for sp in all_sect_prs]
    first_sect_pr = all_sect_prs[0] if all_sect_prs else sect_pr

    ref_sect_pr = first_sect_pr if first_sect_pr is not None else sect_pr
    if ref_sect_pr is not None:
        pg_sz = ref_sect_pr.find(_wtag('pgSz'))
        if pg_sz is None and sect_pr is not None:
            pg_sz = sect_pr.find(_wtag('pgSz'))
        if pg_sz is not None:
            w_tw = _safe_int(pg_sz.get(_wtag('w')))
            h_tw = _safe_int(pg_sz.get(_wtag('h')))
            if w_tw and h_tw:
                setup['page_size'] = _detect_page_size(w_tw / _TWIPS_PER_INCH, h_tw / _TWIPS_PER_INCH)
            orient = _extract_sectpr_orientation(ref_sect_pr)
            if orient:
                setup['orientation'] = orient

        pg_mar = ref_sect_pr.find(_wtag('pgMar'))
        if pg_mar is None and sect_pr is not None:
            pg_mar = sect_pr.find(_wtag('pgMar'))
        if pg_mar is not None:
            left_tw = _safe_int(pg_mar.get(_wtag('left')))
            top_tw = _safe_int(pg_mar.get(_wtag('top')))
            ref_tw = top_tw if top_tw is not None else left_tw
            if ref_tw is not None:
                setup['margin'] = _detect_margin_name(ref_tw / _TWIPS_PER_INCH)
            preset_in = MARGIN_INCHES.get(setup['margin'], 1.0)
            for side in ('top', 'bottom', 'left', 'right'):
                twips = _safe_int(pg_mar.get(_wtag(side)))
                if twips is not None and twips > 0 and twips != round(preset_in * _TWIPS_PER_INCH):
                    setup[f'margin_{side}_in'] = round(twips / _TWIPS_PER_INCH, 4)

        if _is_bool_prop_on(ref_sect_pr.find(_wtag('titlePg'))):
            setup['different_first_page'] = True
        elif sect_pr is not None and _is_bool_prop_on(sect_pr.find(_wtag('titlePg'))):
            setup['different_first_page'] = True

    # First section determines initial document orientation & columns in multi-section docs
    if all_orients and all_orients[0] in ('portrait', 'landscape'):
        setup['orientation'] = all_orients[0]
    if all_cols:
        setup['columns'] = all_cols[0]
    elif sect_pr is not None:
        setup['columns'] = _extract_sectpr_columns(sect_pr)

    def _classify_hf_refs(ref_local: str) -> Tuple[List[str], List[str], bool]:
        default_parts: List[str] = []
        first_parts: List[str] = []
        saw_ref = False
        if sect_pr is None:
            return default_parts, first_parts, saw_ref
        for ref in sect_pr.findall(_wtag(ref_local)):
            saw_ref = True
            rid = ref.get(f'{{{R_NS}}}id')
            if not rid or rid not in rels:
                continue
            target = rels[rid]['target'].lstrip('/')
            if not target.startswith('word/'):
                target = posixpath.normpath(posixpath.join('word', target))
            if target not in names:
                continue
            rtype = (ref.get(_wtag('type')) or 'default').strip().lower()
            if rtype == 'first':
                first_parts.append(target)
            elif rtype == 'default':
                default_parts.append(target)
            elif not default_parts:
                default_parts.append(target)
        return default_parts, first_parts, saw_ref

    header_parts, first_header_parts, saw_hdr_ref = _classify_hf_refs('headerReference')
    footer_parts, first_footer_parts, saw_ftr_ref = _classify_hf_refs('footerReference')

    if not saw_hdr_ref:
        header_parts = sorted(n for n in names if re.fullmatch(r'word/header\d*\.xml', n))
    if not saw_ftr_ref:
        footer_parts = sorted(n for n in names if re.fullmatch(r'word/footer\d*\.xml', n))

    saw_page_field = False
    for hp in header_parts:
        txt, has_pg = _extract_hf_text_and_page_flag(zf.read(hp), parser)
        if has_pg:
            saw_page_field = True
        if txt and not setup['header_text']:
            setup['header_text'] = txt

    for fp in footer_parts:
        txt, has_pg = _extract_hf_text_and_page_flag(zf.read(fp), parser)
        if has_pg:
            saw_page_field = True
        if txt and not setup['footer_text']:
            setup['footer_text'] = txt

    for fhp in first_header_parts:
        txt, has_pg = _extract_hf_text_and_page_flag(zf.read(fhp), parser)
        if has_pg:
            saw_page_field = True
        if txt and not setup.get('first_page_header'):
            setup['first_page_header'] = txt

    for ffp in first_footer_parts:
        txt, has_pg = _extract_hf_text_and_page_flag(zf.read(ffp), parser)
        if has_pg:
            saw_page_field = True
        if txt and not setup.get('first_page_footer'):
            setup['first_page_footer'] = txt

    setup['show_page_numbers'] = saw_page_field
    return setup


def _parse_notes_xml(
    zf: zipfile.ZipFile,
    names: set,
    parser: etree.XMLParser,
    part_path: str,
    item_tag: str,
) -> Dict[str, str]:
    """Parse ``word/footnotes.xml`` or ``word/endnotes.xml`` into ``{id: plain_text}``."""
    notes: Dict[str, str] = {}
    if part_path not in names:
        return notes
    try:
        root = etree.fromstring(zf.read(part_path), parser)
    except Exception:
        return notes

    for el in root.findall(_wtag(item_tag)):
        nid = el.get(_wtag('id'))
        if nid is None:
            continue
        ntype = (el.get(_wtag('type')) or '').strip().lower()
        if ntype in ('separator', 'continuationseparator'):
            continue
        if nid in ('-1', '0') and ntype:
            continue
        para_texts: List[str] = []
        for p_el in el.findall(f'.//{_wtag("p")}'):
            txt = ''.join(t.text or '' for t in p_el.iter(_wtag('t')))
            if txt.strip():
                para_texts.append(txt.strip())
        if not para_texts:
            raw_txt = ''.join(t.text or '' for t in el.iter(_wtag('t'))).strip()
            notes[nid] = raw_txt
        else:
            notes[nid] = '\n'.join(para_texts)
    return notes


def _resolve_zip_image_data_uri(
    zf: zipfile.ZipFile,
    names: set,
    rels: Dict[str, Dict[str, str]],
    r_id: Optional[str],
) -> Optional[str]:
    if not r_id or r_id not in rels:
        return None
    target = rels[r_id]['target']
    if not target:
        return None
    norm = target.replace('\\', '/').lstrip('/')
    if not norm.startswith('word/'):
        norm = posixpath.normpath(posixpath.join('word', norm))
    if norm not in names:
        # fallback search by basename in word/media/
        bname = posixpath.basename(norm)
        cand = f'word/media/{bname}'
        if cand in names:
            norm = cand
        else:
            return None
    try:
        raw = zf.read(norm)
    except Exception:
        return None
    ext = os.path.splitext(norm)[1].lower()
    mime = _MIME_BY_EXT.get(ext, 'image/png')
    b64 = base64.b64encode(raw).decode('ascii')
    return f'data:{mime};base64,{b64}'


def _marks_key(marks: List[dict]) -> str:
    import json
    return json.dumps(marks, sort_keys=True, ensure_ascii=False)


def _merge_inline_nodes(nodes: List[dict]) -> List[dict]:
    merged: List[dict] = []
    for node in nodes:
        if node.get('type') == 'text':
            if not node.get('text'):
                continue
            marks = node.get('marks') or []
            if merged and merged[-1].get('type') == 'text' and _marks_key(merged[-1].get('marks') or []) == _marks_key(marks):
                merged[-1]['text'] += node['text']
                continue
            clean_node: Dict[str, Any] = {'type': 'text', 'text': node['text']}
            if marks:
                clean_node['marks'] = marks
            merged.append(clean_node)
        else:
            merged.append(node)
    return merged


def _extract_run_marks(r_el: etree._Element) -> List[dict]:
    marks: List[dict] = []
    rpr = r_el.find(_wtag('rPr'))
    if rpr is None:
        return marks

    rstyle_el = rpr.find(_wtag('rStyle'))
    rstyle_val = (rstyle_el.get(_wtag('val')) if rstyle_el is not None else '') or ''

    if _is_bool_prop_on(rpr.find(_wtag('b'))) or _is_bool_prop_on(rpr.find(_wtag('bCs'))):
        marks.append({'type': 'bold'})
    if _is_bool_prop_on(rpr.find(_wtag('i'))) or _is_bool_prop_on(rpr.find(_wtag('iCs'))):
        marks.append({'type': 'italic'})

    u_el = rpr.find(_wtag('u'))
    if u_el is not None:
        u_val = (u_el.get(_wtag('val')) or 'single').strip().lower()
        if u_val not in ('none', '0', 'false'):
            marks.append({'type': 'underline'})

    if _is_bool_prop_on(rpr.find(_wtag('strike'))) or _is_bool_prop_on(rpr.find(_wtag('dstrike'))):
        marks.append({'type': 'strike'})

    vert_el = rpr.find(_wtag('vertAlign'))
    if vert_el is not None:
        vval = (vert_el.get(_wtag('val')) or '').strip().lower()
        if vval == 'superscript':
            marks.append({'type': 'superscript'})
        elif vval == 'subscript':
            marks.append({'type': 'subscript'})

    rfonts = rpr.find(_wtag('rFonts'))
    font_name = None
    if rfonts is not None:
        font_name = (
            rfonts.get(_wtag('ascii'))
            or rfonts.get(_wtag('hAnsi'))
            or rfonts.get(_wtag('cs'))
        )

    is_code = rstyle_val.strip().lower() in ('code', 'htmlcode', 'verbatimchar', 'inlinecode')
    if font_name and font_name.strip().lower() in _MONO_FONTS:
        is_code = True

    if is_code:
        marks.append({'type': 'code'})

    text_style_attrs: Dict[str, Any] = {}
    color_el = rpr.find(_wtag('color'))
    if color_el is not None:
        cval = (color_el.get(_wtag('val')) or '').strip()
        if cval and cval.lower() != 'auto':
            norm_c = _normalize_hex(cval)
            if norm_c:
                text_style_attrs['color'] = norm_c

    if font_name and not is_code:
        text_style_attrs['fontFamily'] = font_name.strip()

    sz_el = rpr.find(_wtag('sz'))
    if sz_el is None:
        sz_el = rpr.find(_wtag('szCs'))
    if sz_el is not None:
        half_pts = _safe_int(sz_el.get(_wtag('val')))
        if half_pts and half_pts > 0 and not (is_code and half_pts == 18):
            pt = half_pts / 2.0
            text_style_attrs['fontSize'] = f'{int(pt) if pt == int(pt) else pt}pt'

    if text_style_attrs:
        marks.append({'type': 'textStyle', 'attrs': text_style_attrs})

    hl_el = rpr.find(_wtag('highlight'))
    if hl_el is not None:
        hval = (hl_el.get(_wtag('val')) or '').strip().lower()
        if hval and hval != 'none':
            hl_hex = _HIGHLIGHT_TO_HEX.get(hval, '#fef08a')
            marks.append({'type': 'highlight', 'attrs': {'color': hl_hex}})
    else:
        shd_el = rpr.find(_wtag('shd'))
        if shd_el is not None and not is_code:
            fill = (shd_el.get(_wtag('fill')) or '').strip()
            if fill and fill.lower() not in ('auto', 'clear', 'ffffff'):
                norm_hl = _normalize_hex(fill)
                if norm_hl:
                    marks.append({'type': 'highlight', 'attrs': {'color': norm_hl}})

    return marks


def _parse_css_dim_px(val_str: str) -> Optional[int]:
    m = re.match(r'^\s*([0-9]+(?:\.[0-9]+)?)\s*(pt|px|in|cm|mm)?\s*$', val_str or '', re.IGNORECASE)
    if not m:
        return None
    num = float(m.group(1))
    unit = (m.group(2) or 'pt').lower()
    if unit == 'pt':
        return max(1, round(num * 96.0 / 72.0))
    if unit == 'in':
        return max(1, round(num * 96.0))
    if unit == 'cm':
        return max(1, round(num * 96.0 / 2.54))
    if unit == 'mm':
        return max(1, round(num * 96.0 / 25.4))
    return max(1, round(num))


def _extract_anchor_wrap_align(drawing_el: etree._Element, para_align: Optional[str]) -> Tuple[str, str]:
    anchor_el = drawing_el.find(f'{{{WP_NS}}}anchor')
    if anchor_el is not None:
        has_side_wrap = any(
            anchor_el.find(f'{{{WP_NS}}}{wt}') is not None
            for wt in ('wrapSquare', 'wrapTight', 'wrapThrough')
        )
        pos_h = anchor_el.find(f'{{{WP_NS}}}positionH')
        h_align_el = pos_h.find(f'{{{WP_NS}}}align') if pos_h is not None else None
        h_align = (h_align_el.text or '').strip().lower() if h_align_el is not None else ''
        if has_side_wrap and h_align in ('left', 'right'):
            return h_align, h_align
        if h_align in ('left', 'center', 'right'):
            return 'block', h_align
    if para_align in ('left', 'center', 'right'):
        return 'block', para_align
    return 'block', 'center'


def _extract_native_word_shape(
    drawing_el: etree._Element,
    para_align: Optional[str],
) -> Optional[dict]:
    """Parse native OOXML DrawingML (<wps:wsp>) or VML shapes into a shapeBlock node."""
    wsp = drawing_el.find(f'.//{{{WPS_NS}}}wsp')
    if wsp is not None:
        prst_geom = wsp.find(f'.//{{{A_NS}}}prstGeom')
        prst = (prst_geom.get('prst') or '').strip() if prst_geom is not None else ''
        if not prst:
            return None

        extent = drawing_el.find(f'.//{{{WP_NS}}}extent')
        if extent is None:
            extent = wsp.find(f'.//{{{A_NS}}}ext')
        cx = _safe_int(extent.get('cx')) if extent is not None else None
        cy = _safe_int(extent.get('cy')) if extent is not None else None
        w_px = max(16, round(cx / _EMU_PER_PX)) if cx and cx > 0 else None
        h_px = max(12, round(cy / _EMU_PER_PX)) if cy and cy > 0 else None

        prst_low = prst.lower()
        if prst_low in ('line', 'straightconnector1', 'connector'):
            if w_px is not None and h_px is not None and h_px > max(24, w_px * 1.4):
                stype = 'vline'
                w_px = min(28, max(18, w_px))
            else:
                stype = 'hline'
                h_px = max(16, min(28, h_px or 18))
        elif 'arrow' in prst_low:
            stype = 'arrow'
            h_px = max(18, min(32, h_px or 24))
        elif prst_low in ('roundrect', 'round1rect', 'round2samerect'):
            stype = 'roundRect'
        elif prst_low in ('ellipse', 'oval', 'circle'):
            stype = 'ellipse'
        elif prst_low == 'rect':
            stype = 'rect'
        else:
            stype = 'rect'

        sp_pr_found = wsp.find(f'{{{WPS_NS}}}spPr')
        sp_pr = sp_pr_found if sp_pr_found is not None else wsp
        ln_el = sp_pr.find(f'{{{A_NS}}}ln')
        sw = 2
        scolor = 'currentColor'
        sstyle = 'solid'
        if ln_el is not None:
            ln_w = _safe_int(ln_el.get('w'))
            if ln_w and ln_w > 0:
                sw = max(1, min(12, round(ln_w / 12700.0)))
            cmpd = (ln_el.get('cmpd') or '').lower()
            if cmpd == 'dbl':
                sstyle = 'double'
            dash_el = ln_el.find(f'{{{A_NS}}}prstDash')
            if dash_el is not None:
                dval = (dash_el.get('val') or '').lower()
                if 'dot' in dval and 'dash' not in dval:
                    sstyle = 'dotted'
                elif 'dash' in dval:
                    sstyle = 'dashed'
            ln_fill = ln_el.find(f'{{{A_NS}}}solidFill')
            if ln_fill is not None:
                srgb = ln_fill.find(f'{{{A_NS}}}srgbClr')
                if srgb is not None and srgb.get('val'):
                    scolor = _normalize_hex(srgb.get('val')) or scolor

        fcolor = 'none'
        sp_fill = sp_pr.find(f'{{{A_NS}}}solidFill')
        if sp_fill is not None:
            f_srgb = sp_fill.find(f'{{{A_NS}}}srgbClr')
            if f_srgb is not None and f_srgb.get('val'):
                fcolor = _normalize_hex(f_srgb.get('val')) or 'none'

        tx_parts = [
            t.text for t in wsp.findall(f'.//{{{WPS_NS}}}txbx//{{{W_NS}}}t') if t.text
        ]
        label = ' '.join(''.join(tx_parts).split())
        wrap, align = _extract_anchor_wrap_align(drawing_el, para_align)
        xfrm_el = sp_pr.find(f'{{{A_NS}}}xfrm')
        raw_rot = _safe_int(xfrm_el.get('rot')) if xfrm_el is not None else None
        rot_deg = (round(raw_rot / 60000.0) % 360) if raw_rot else 0

        return {
            'type': 'shapeBlock',
            'attrs': normalize_shape_attrs({
                'shapeType': stype,
                'width': w_px,
                'height': h_px,
                'strokeColor': scolor,
                'strokeWidth': sw,
                'strokeStyle': sstyle,
                'fillColor': fcolor,
                'align': align,
                'wrap': wrap,
                'rotation': rot_deg,
                'label': label,
            }),
        }

    # Fallback: VML shape inside <w:pict> (<v:line>, <v:rect>, <v:roundrect>, <v:oval>)
    for tag_name in ('line', 'rect', 'roundrect', 'oval'):
        v_el = drawing_el.find(f'.//{{{V_NS}}}{tag_name}')
        if v_el is None and drawing_el.tag == f'{{{V_NS}}}{tag_name}':
            v_el = drawing_el
        if v_el is None:
            continue

        style_map: Dict[str, str] = {}
        for part in (v_el.get('style') or '').split(';'):
            if ':' in part:
                k, v = part.split(':', 1)
                style_map[k.strip().lower()] = v.strip()

        w_px = _parse_css_dim_px(style_map.get('width', ''))
        h_px = _parse_css_dim_px(style_map.get('height', ''))

        if tag_name == 'line':
            from_pt = (v_el.get('from') or '').split(',')
            to_pt = (v_el.get('to') or '').split(',')
            dx_val = 0
            dy_val = 0
            if len(from_pt) == 2 and len(to_pt) == 2:
                fx = _parse_css_dim_px(from_pt[0]) or 0
                fy = _parse_css_dim_px(from_pt[1]) or 0
                tx = _parse_css_dim_px(to_pt[0]) or 0
                ty = _parse_css_dim_px(to_pt[1]) or 0
                dx_val = abs(tx - fx)
                dy_val = abs(ty - fy)
            if (dy_val > dx_val and dy_val > 10) or (h_px and w_px and h_px > w_px * 1.4):
                stype = 'vline'
                h_px = h_px or max(60, dy_val)
                w_px = 20
            else:
                stype = 'hline'
                w_px = w_px or max(120, dx_val)
                h_px = 18
        elif tag_name == 'roundrect':
            stype = 'roundRect'
        elif tag_name == 'oval':
            stype = 'ellipse'
        else:
            stype = 'rect'

        sw = _parse_css_dim_px(v_el.get('strokeweight') or '') or 2
        sw = max(1, min(12, sw))
        scolor = _normalize_hex(v_el.get('strokecolor') or '') or 'currentColor'
        fcolor = _normalize_hex(v_el.get('fillcolor') or '') or 'none'
        if (v_el.get('filled') or '').strip().lower() in ('f', 'false'):
            fcolor = 'none'

        sstyle = 'solid'
        v_stroke = v_el.find(f'{{{V_NS}}}stroke')
        if v_stroke is not None:
            dsh = (v_stroke.get('dashstyle') or '').lower()
            lsty = (v_stroke.get('linestyle') or '').lower()
            if lsty in ('thinthin', 'thinthick', 'thickthin'):
                sstyle = 'double'
            elif 'dot' in dsh and 'dash' not in dsh:
                sstyle = 'dotted'
            elif 'dash' in dsh:
                sstyle = 'dashed'

        tx_parts = [t.text for t in v_el.findall(f'.//{{{W_NS}}}t') if t.text]
        label = ' '.join(''.join(tx_parts).split())
        align = para_align if para_align in ('left', 'center', 'right') else 'center'

        return {
            'type': 'shapeBlock',
            'attrs': normalize_shape_attrs({
                'shapeType': stype,
                'width': w_px,
                'height': h_px,
                'strokeColor': scolor,
                'strokeWidth': sw,
                'strokeStyle': sstyle,
                'fillColor': fcolor,
                'align': align,
                'wrap': 'block',
                'label': label,
            }),
        }
    return None


def _extract_drawing_node(
    drawing_el: etree._Element,
    zf: zipfile.ZipFile,
    names: set,
    rels: Dict[str, Dict[str, str]],
    para_align: Optional[str],
) -> Optional[dict]:
    doc_pr = drawing_el.find(f'.//{{{WP_NS}}}docPr')
    if doc_pr is not None:
        raw_title = (doc_pr.get('title') or '').strip()
        if raw_title.startswith('shape:'):
            try:
                parsed_shape = json.loads(raw_title[len('shape:'):].strip())
                if isinstance(parsed_shape, dict):
                    return {'type': 'shapeBlock', 'attrs': normalize_shape_attrs(parsed_shape)}
            except (TypeError, ValueError):
                pass

    blip = drawing_el.find(f'.//{{{A_NS}}}blip')
    r_id = None
    if blip is not None:
        r_id = blip.get(f'{{{R_NS}}}embed') or blip.get(f'{{{R_NS}}}link')
    if not r_id:
        imagedata = drawing_el.find(f'.//{{{V_NS}}}imagedata')
        if imagedata is not None:
            r_id = imagedata.get(f'{{{R_NS}}}id')
    if not r_id:
        return _extract_native_word_shape(drawing_el, para_align)

    data_uri = _resolve_zip_image_data_uri(zf, names, rels, r_id)
    if not data_uri:
        return None

    attrs: Dict[str, Any] = {'src': data_uri}
    doc_pr = drawing_el.find(f'.//{{{WP_NS}}}docPr')
    alt = ''
    if doc_pr is not None:
        descr_val = (doc_pr.get('descr') or '').strip()
        title_val = (doc_pr.get('title') or '').strip()
        if title_val.startswith('caption:'):
            cap_text = title_val[len('caption:'):].strip()
            if cap_text:
                attrs['caption'] = cap_text
            title_val = ''
        alt = descr_val or title_val or (doc_pr.get('name') or '').strip()
    if alt:
        attrs['alt'] = alt

    extent = drawing_el.find(f'.//{{{WP_NS}}}extent')
    if extent is None:
        extent = drawing_el.find(f'.//{{{A_NS}}}ext')
    if extent is not None:
        cx = _safe_int(extent.get('cx'))
        cy = _safe_int(extent.get('cy'))
        if cx and cx > 0:
            attrs['width'] = max(1, round(cx / _EMU_PER_PX))
        if cy and cy > 0:
            attrs['height'] = max(1, round(cy / _EMU_PER_PX))

    anchor_el = drawing_el.find(f'{{{WP_NS}}}anchor')
    if anchor_el is not None:
        has_side_wrap = any(
            anchor_el.find(f'{{{WP_NS}}}{wt}') is not None
            for wt in ('wrapSquare', 'wrapTight', 'wrapThrough')
        )
        pos_h = anchor_el.find(f'{{{WP_NS}}}positionH')
        h_align_el = pos_h.find(f'{{{WP_NS}}}align') if pos_h is not None else None
        h_align = (h_align_el.text or '').strip().lower() if h_align_el is not None else ''
        if has_side_wrap and h_align in ('left', 'right'):
            attrs['wrap'] = h_align
            attrs['align'] = h_align
        elif h_align in ('left', 'center', 'right'):
            attrs['align'] = h_align

    if 'align' not in attrs and para_align in ('left', 'center', 'right'):
        attrs['align'] = para_align

    xfrm = drawing_el.find(f'.//{{{A_NS}}}xfrm')
    if xfrm is not None:
        raw_rot = _safe_int(xfrm.get('rot'))
        if raw_rot:
            rot_deg = round(raw_rot / 60000.0) % 360
            if rot_deg:
                attrs['rotation'] = rot_deg

    return {'type': 'image', 'attrs': attrs}


def _dedupe_marks(marks: List[dict]) -> List[dict]:
    seen = set()
    out: List[dict] = []
    for m in marks:
        key = _marks_key([m])
        if key not in seen:
            seen.add(key)
            out.append(m)
    return out


def _infer_ref_label(display: str) -> str:
    m = re.match(r'^\s*(Figure|Table|Equation)\b', display or '', re.IGNORECASE)
    return m.group(1).capitalize() if m else 'Figure'


def _parse_field_ref(instr: str) -> Optional[str]:
    m = re.match(r'^\s*REF\s+(?:"([^"]+)"|([^\s\\]+))(?:\s|$)', instr or '', re.IGNORECASE)
    if not m:
        return None
    return (m.group(1) or m.group(2) or '').strip() or None


def _parse_field_seq(instr: str) -> Optional[str]:
    m = re.match(r'^\s*SEQ\s+(?:"([^"]+)"|([^\s\\]+))(?:\s|$)', instr or '', re.IGNORECASE)
    if not m:
        return None
    lbl = (m.group(1) or m.group(2) or '').strip()
    return lbl if lbl.lower() in ('figure', 'table', 'equation') else None


def _parse_field_hyperlink(instr: str) -> str:
    """Extract href from a legacy Word HYPERLINK field instruction string."""
    s = (instr or '').strip()
    if not re.match(r'^HYPERLINK(?:\s|$)', s, re.IGNORECASE):
        return ''
    rest = s[len('HYPERLINK'):].strip()
    url = ''
    if rest and not rest.startswith('\\'):
        m_url = re.match(r'^(?:"([^"]+)"|([^\s\\]+))', rest)
        if m_url:
            url = (m_url.group(1) or m_url.group(2) or '').strip()
            rest = rest[m_url.end():].strip()
    anchor = ''
    m_anchor = re.search(r'(?:^|\s)\\l\s+(?:"([^"]+)"|([^\s\\]+))', rest, re.IGNORECASE)
    if m_anchor:
        anchor = (m_anchor.group(1) or m_anchor.group(2) or '').strip()
    if url and anchor:
        if '#' not in url:
            return f'{url}#{anchor}'
        return url
    if url:
        return url
    if anchor:
        return f'#{anchor}'
    return ''


def _parse_paragraph_segments(
    p_el: etree._Element,
    zf: zipfile.ZipFile,
    names: set,
    rels: Dict[str, Dict[str, str]],
    cid_to_thread: Dict[str, str],
    active_comments: List[str],
    para_align: Optional[str],
    seq_infos_out: Optional[List[Tuple[str, Optional[int]]]] = None,
    notes_ctx: Optional[dict] = None,
) -> List[List[dict]]:
    """Parse a <w:p> into one or more inline node lists (splitting on page breaks)."""
    segments: List[List[dict]] = [[]]
    field_stack: List[Dict[str, Any]] = []

    def _emit_inline(node: dict):
        if field_stack and field_stack[-1]['in_result'] and field_stack[-1]['kind'] in ('REF', 'SEQ', 'HYPERLINK'):
            field_stack[-1]['result_nodes'].append(node)
        else:
            segments[-1].append(node)

    def _emit_text(txt: str, marks: List[dict]):
        if not txt:
            return
        node: Dict[str, Any] = {'type': 'text', 'text': txt}
        all_marks = list(marks)
        for tid in active_comments:
            all_marks.append({'type': 'comment', 'attrs': {'commentId': tid}})
        if all_marks:
            node['marks'] = _dedupe_marks(all_marks)
        _emit_inline(node)

    def _walk_run(r_el: etree._Element, extra_marks: List[dict]):
        base_marks = _extract_run_marks(r_el) + extra_marks
        has_note_ref = (
            r_el.find(_wtag('footnoteReference')) is not None
            or r_el.find(_wtag('endnoteReference')) is not None
        )
        for child in r_el:
            tag = child.tag
            if tag == _wtag('fldChar'):
                ftype = (child.get(_wtag('fldCharType')) or '').lower()
                if ftype == 'begin':
                    field_stack.append({'instr': '', 'in_result': False, 'kind': '', 'result_nodes': []})
                elif ftype == 'separate':
                    if field_stack:
                        top = field_stack[-1]
                        top['in_result'] = True
                        if _parse_field_ref(top['instr']):
                            top['kind'] = 'REF'
                        elif _parse_field_seq(top['instr']):
                            top['kind'] = 'SEQ'
                        elif _parse_field_hyperlink(top['instr']):
                            top['kind'] = 'HYPERLINK'
                elif ftype == 'end':
                    if field_stack:
                        frame = field_stack.pop()
                        bm = _parse_field_ref(frame['instr'])
                        if bm:
                            display = ''.join(
                                n.get('text', '') for n in frame['result_nodes'] if n.get('type') == 'text'
                            ).strip() or bm
                            _emit_inline({
                                'type': 'crossRef',
                                'attrs': {
                                    'targetId': bm,
                                    'label': _infer_ref_label(display),
                                    'display': display,
                                },
                            })
                        else:
                            seq_lbl = _parse_field_seq(frame['instr'])
                            if seq_lbl and seq_infos_out is not None:
                                num_txt = ''.join(
                                    n.get('text', '') for n in frame['result_nodes'] if n.get('type') == 'text'
                                ).strip()
                                seq_infos_out.append((seq_lbl, _safe_int(num_txt)))
                            hl_href = _parse_field_hyperlink(frame['instr'])
                            for rn in frame['result_nodes']:
                                if hl_href and rn.get('type') == 'text':
                                    marks = list(rn.get('marks') or [])
                                    if not any(m.get('type') == 'link' for m in marks):
                                        marks.append({'type': 'link', 'attrs': {'href': hl_href}})
                                    rn = {**rn, 'marks': _dedupe_marks(marks)}
                                _emit_inline(rn)
                continue
            if tag == _wtag('instrText'):
                if field_stack and not field_stack[-1]['in_result']:
                    field_stack[-1]['instr'] += (child.text or '')
                continue
            if field_stack and not field_stack[-1]['in_result']:
                continue
            if tag == _wtag('footnoteReference'):
                nid = child.get(_wtag('id')) or ''
                if notes_ctx is not None:
                    notes_ctx['fn_seq'][0] += 1
                    seq = notes_ctx['fn_seq'][0]
                    note_text = notes_ctx['footnotes'].get(nid, '')
                else:
                    seq = _safe_int(nid, 1) or 1
                    note_text = ''
                _emit_inline({
                    'type': 'footnote',
                    'attrs': {
                        'id': f'fn-{nid}',
                        'number': seq,
                        'text': note_text,
                        'kind': 'footnote',
                    },
                })
                continue
            if tag == _wtag('endnoteReference'):
                nid = child.get(_wtag('id')) or ''
                if notes_ctx is not None:
                    notes_ctx['en_seq'][0] += 1
                    seq = notes_ctx['en_seq'][0]
                    note_text = notes_ctx['endnotes'].get(nid, '')
                else:
                    seq = _safe_int(nid, 1) or 1
                    note_text = ''
                _emit_inline({
                    'type': 'footnote',
                    'attrs': {
                        'id': f'en-{nid}',
                        'number': seq,
                        'text': note_text,
                        'kind': 'endnote',
                    },
                })
                continue
            if tag in (_wtag('t'), _wtag('delText')):
                if has_note_ref and (child.text or '').strip().isdigit():
                    continue
                _emit_text(child.text or '', base_marks)
            elif tag == _wtag('tab'):
                _emit_text('\t', base_marks)
            elif tag == _wtag('noBreakHyphen'):
                _emit_text('-', base_marks)
            elif tag in (_wtag('br'), _wtag('cr')):
                br_type = (child.get(_wtag('type')) or '').strip().lower()
                if br_type == 'page':
                    segments.append([])
                else:
                    _emit_inline({'type': 'hardBreak'})
            elif tag in (_wtag('drawing'), _wtag('pict')):
                img_node = _extract_drawing_node(child, zf, names, rels, para_align)
                if img_node is not None:
                    _emit_inline(img_node)
            elif tag == f'{{{MC_NS}}}AlternateContent':
                choice_el = child.find(f'{{{MC_NS}}}Choice')
                fallback_el = child.find(f'{{{MC_NS}}}Fallback')
                branch = choice_el if choice_el is not None else fallback_el
                if branch is not None:
                    inner_draw = branch.find(_wtag('drawing'))
                    if inner_draw is None:
                        inner_draw = branch.find(_wtag('pict'))
                    if inner_draw is not None:
                        img_node = _extract_drawing_node(inner_draw, zf, names, rels, para_align)
                        if img_node is not None:
                            _emit_inline(img_node)

    def _walk_container(container: etree._Element, extra_marks: List[dict]):
        for child in container:
            tag = child.tag
            if tag == _wtag('pPr'):
                continue
            if tag == _wtag('commentRangeStart'):
                cid = child.get(_wtag('id'))
                tid = cid_to_thread.get(cid or '')
                if tid and tid not in active_comments:
                    active_comments.append(tid)
            elif tag == _wtag('commentRangeEnd'):
                cid = child.get(_wtag('id'))
                tid = cid_to_thread.get(cid or '')
                if tid and tid in active_comments:
                    active_comments.remove(tid)
            elif tag == _wtag('r'):
                _walk_run(child, extra_marks)
            elif tag == _wtag('hyperlink'):
                rid = child.get(f'{{{R_NS}}}id')
                anchor = child.get(_wtag('anchor'))
                href = ''
                if rid and rid in rels:
                    href = rels[rid]['target']
                elif anchor:
                    href = f'#{anchor}'
                link_marks = list(extra_marks)
                if href:
                    link_marks.append({'type': 'link', 'attrs': {'href': href}})
                _walk_container(child, link_marks)
            elif tag == _wtag('ins'):
                ins_id = child.get(_wtag('id')) or ''
                ins_mark = {
                    'type': 'insertion',
                    'attrs': {
                        'changeId': f'docx-ins-{ins_id}' if ins_id else 'docx-ins',
                        'author': child.get(_wtag('author')) or '',
                        'date': child.get(_wtag('date')) or '',
                    },
                }
                filtered_marks = [
                    m for m in extra_marks
                    if m.get('type') not in ('insertion', 'deletion')
                ]
                _walk_container(child, filtered_marks + [ins_mark])
            elif tag == _wtag('del'):
                del_id = child.get(_wtag('id')) or ''
                del_mark = {
                    'type': 'deletion',
                    'attrs': {
                        'changeId': f'docx-del-{del_id}' if del_id else 'docx-del',
                        'author': child.get(_wtag('author')) or '',
                        'date': child.get(_wtag('date')) or '',
                    },
                }
                filtered_marks = [
                    m for m in extra_marks
                    if m.get('type') not in ('insertion', 'deletion')
                ]
                _walk_container(child, filtered_marks + [del_mark])
            elif tag == _wtag('fldSimple'):
                instr_s = child.get(_wtag('instr')) or ''
                bm = _parse_field_ref(instr_s)
                if bm:
                    display = ''.join(t.text or '' for t in child.findall(f'.//{_wtag("t")}')).strip() or bm
                    _emit_inline({
                        'type': 'crossRef',
                        'attrs': {
                            'targetId': bm,
                            'label': _infer_ref_label(display),
                            'display': display,
                        },
                    })
                    continue
                seq_lbl = _parse_field_seq(instr_s)
                if seq_lbl and seq_infos_out is not None:
                    num_txt = ''.join(t.text or '' for t in child.findall(f'.//{_wtag("t")}')).strip()
                    seq_infos_out.append((seq_lbl, _safe_int(num_txt)))
                hl_href = _parse_field_hyperlink(instr_s)
                if hl_href:
                    link_marks = list(extra_marks)
                    if not any(m.get('type') == 'link' for m in link_marks):
                        link_marks.append({'type': 'link', 'attrs': {'href': hl_href}})
                    _walk_container(child, link_marks)
                else:
                    _walk_container(child, extra_marks)
            elif tag in (_wtag('sdt'), _wtag('sdtContent'), _wtag('smartTag')):
                _walk_container(child, extra_marks)

    _walk_container(p_el, [])
    return [_merge_inline_nodes(seg) for seg in segments]


def _extract_para_attrs(p_el: etree._Element) -> Tuple[Dict[str, Any], Optional[str], Optional[Tuple[str, int]], Optional[str]]:
    """Extract paragraph attrs, styleId, (numId, ilvl), and section-break orientation."""
    attrs: Dict[str, Any] = {}
    ppr = p_el.find(_wtag('pPr'))
    style_id: Optional[str] = None
    num_info: Optional[Tuple[str, int]] = None
    sect_orient: Optional[str] = None
    has_sect_break = False

    if ppr is not None:
        pstyle = ppr.find(_wtag('pStyle'))
        if pstyle is not None:
            style_id = pstyle.get(_wtag('val'))

        jc = ppr.find(_wtag('jc'))
        if jc is not None:
            jval = (jc.get(_wtag('val')) or '').strip().lower()
            if jval in ('left', 'start'):
                attrs['textAlign'] = 'left'
            elif jval == 'center':
                attrs['textAlign'] = 'center'
            elif jval in ('right', 'end'):
                attrs['textAlign'] = 'right'
            elif jval in ('both', 'distribute'):
                attrs['textAlign'] = 'justify'

        spacing = ppr.find(_wtag('spacing'))
        if spacing is not None:
            line_val = _safe_int(spacing.get(_wtag('line')))
            line_rule = (spacing.get(_wtag('lineRule')) or 'auto').strip().lower()
            if line_val and line_rule == 'auto':
                attrs['lineHeight'] = round(line_val / 240.0, 2)
            before_val = _safe_int(spacing.get(_wtag('before')))
            if before_val is not None:
                attrs['spaceBefore'] = round(before_val / 20.0, 1)
            after_val = _safe_int(spacing.get(_wtag('after')))
            if after_val is not None:
                attrs['spaceAfter'] = round(after_val / 20.0, 1)

        num_pr = ppr.find(_wtag('numPr'))
        if num_pr is not None:
            num_id_el = num_pr.find(_wtag('numId'))
            ilvl_el = num_pr.find(_wtag('ilvl'))
            nid = num_id_el.get(_wtag('val')) if num_id_el is not None else None
            if nid and nid != '0':
                ilvl = _safe_int(ilvl_el.get(_wtag('val')) if ilvl_el is not None else None, 0) or 0
                num_info = (nid, ilvl)

        ind_el = ppr.find(_wtag('ind'))
        if ind_el is not None:
            left_tw = _safe_int(ind_el.get(_wtag('left')) or ind_el.get(_wtag('start')))
            if left_tw is not None and left_tw > 0:
                left_px = round(left_tw / 15.0)
                if left_px > 0:
                    attrs['leftIndent'] = left_px
            first_tw = _safe_int(ind_el.get(_wtag('firstLine')))
            hang_tw = _safe_int(ind_el.get(_wtag('hanging')))
            if first_tw is not None and first_tw > 0:
                first_px = round(first_tw / 15.0)
                if first_px > 0:
                    attrs['firstLineIndent'] = first_px
            elif hang_tw is not None and hang_tw > 0:
                hang_px = round(hang_tw / 15.0)
                if hang_px > 0:
                    attrs['firstLineIndent'] = -hang_px

        tabs_el = ppr.find(_wtag('tabs'))
        if tabs_el is not None:
            stops: List[int] = []
            for tab_el in tabs_el.findall(_wtag('tab')):
                tval = (tab_el.get(_wtag('val')) or 'left').strip().lower()
                if tval == 'clear':
                    continue
                pos_tw = _safe_int(tab_el.get(_wtag('pos')))
                if pos_tw is not None and pos_tw > 0:
                    px = round(pos_tw / 15.0)
                    if px > 0 and px not in stops:
                        stops.append(px)
            if stops:
                attrs['tabStops'] = sorted(stops)

        sect_pr = ppr.find(_wtag('sectPr'))
        if sect_pr is not None:
            has_sect_break = True
            sect_orient = _extract_sectpr_orientation(sect_pr)

    return attrs, style_id, num_info, ((sect_orient or '') if has_sect_break else None)


def _extract_para_format_hints(p_el: etree._Element) -> Dict[str, Any]:
    """Extract paragraph shading, left border, monospace rPr, and left indent hints."""
    hints: Dict[str, Any] = {}
    ppr = p_el.find(_wtag('pPr'))
    if ppr is None:
        return hints

    shd = ppr.find(_wtag('shd'))
    if shd is not None:
        fill = (shd.get(_wtag('fill')) or '').strip().lower()
        if fill and fill not in ('auto', 'clear', 'ffffff', 'none'):
            hints['shd_fill'] = fill

    pbdr = ppr.find(_wtag('pBdr'))
    if pbdr is not None:
        left_b = pbdr.find(_wtag('left'))
        if left_b is not None:
            bval = (left_b.get(_wtag('val')) or '').strip().lower()
            if bval and bval not in ('none', 'nil'):
                hints['left_border'] = True
                hints['left_border_color'] = (left_b.get(_wtag('color')) or '').strip().lower()
        bot_b = pbdr.find(_wtag('bottom'))
        if bot_b is not None:
            bval = (bot_b.get(_wtag('val')) or '').strip().lower()
            if bval and bval not in ('none', 'nil', ''):
                hints['bottom_border'] = {
                    'val': bval,
                    'sz': _safe_int(bot_b.get(_wtag('sz')), 4) or 4,
                    'color': (bot_b.get(_wtag('color')) or '').strip().lower(),
                }

    prpr = ppr.find(_wtag('rPr'))
    if prpr is not None:
        rfonts = prpr.find(_wtag('rFonts'))
        if rfonts is not None:
            fn = (
                rfonts.get(_wtag('ascii'))
                or rfonts.get(_wtag('hAnsi'))
                or rfonts.get(_wtag('cs'))
                or ''
            ).strip().lower()
            if fn in _MONO_FONTS:
                hints['mono_font'] = True

    ind = ppr.find(_wtag('ind'))
    if ind is not None:
        left_twips = _safe_int(ind.get(_wtag('left')) or ind.get(_wtag('start')))
        if left_twips and left_twips > 0:
            hints['left_indent'] = left_twips

    return hints


def _strip_inline_prefix(inline_nodes: List[dict], prefix_len: int) -> List[dict]:
    """Strip ``prefix_len`` characters from leading text nodes while preserving marks."""
    if prefix_len <= 0:
        return list(inline_nodes)
    rem = prefix_len
    out: List[dict] = []
    for node in inline_nodes:
        if rem > 0 and node.get('type') == 'text':
            txt = node.get('text', '')
            if len(txt) <= rem:
                rem -= len(txt)
                continue
            trimmed = dict(node)
            trimmed['text'] = txt[rem:]
            rem = 0
            out.append(trimmed)
        else:
            rem = 0
            out.append(node)
    return out


def _try_make_caption_block(
    inline_nodes: List[dict],
    style_name: str,
    seq_infos: List[Tuple[str, Optional[int]]],
    para_bookmarks: List[str],
    cap_auto_counter: List[int],
    cap_label_counters: Dict[str, int],
) -> Optional[dict]:
    """Return a caption ProseMirror block if paragraph carries a SEQ field or Caption style prefix."""
    leading_parts: List[str] = []
    for n in inline_nodes:
        if n.get('type') == 'text':
            leading_parts.append(n.get('text', ''))
        else:
            break
    leading_text = ''.join(leading_parts)

    seq_match = next(
        ((lbl.strip().capitalize(), num) for lbl, num in seq_infos if lbl.strip().lower() in ('figure', 'table', 'equation')),
        None,
    )
    if seq_match is not None:
        label, seq_num = seq_match
        m_pref = re.match(
            r'^(?:(Figure|Table|Equation)\s+)?(\d+)\s*(?:[:.\-–—]\s*|\s+)?',
            leading_text,
            re.IGNORECASE,
        )
        if m_pref:
            if m_pref.group(1):
                label = m_pref.group(1).capitalize()
            number = int(m_pref.group(2)) if m_pref.group(2) else (seq_num or 1)
            body_nodes = _strip_inline_prefix(inline_nodes, m_pref.end())
        else:
            number = seq_num if seq_num is not None else (cap_label_counters.get(label, 0) + 1)
            body_nodes = list(inline_nodes)
    elif (style_name or '').strip().lower() == 'caption':
        m_cap = re.match(r'^(Figure|Table|Equation)\s+(\d+)\s*:\s*', leading_text, re.IGNORECASE)
        if not m_cap:
            return None
        label = m_cap.group(1).capitalize()
        number = int(m_cap.group(2))
        body_nodes = _strip_inline_prefix(inline_nodes, m_cap.end())
    else:
        return None

    cap_label_counters[label] = max(cap_label_counters.get(label, 0), number)
    if para_bookmarks:
        caption_id = para_bookmarks[0]
    else:
        caption_id = f'cap-{cap_auto_counter[0]}'
        cap_auto_counter[0] += 1

    blk: Dict[str, Any] = {
        'type': 'caption',
        'attrs': {
            'label': label,
            'captionId': caption_id,
            'number': number,
        },
    }
    if body_nodes:
        blk['content'] = body_nodes
    return blk


def _make_paragraph_or_image_blocks(
    inline_nodes: List[dict],
    para_attrs: Dict[str, Any],
    style_name: str,
    para_hints: Optional[Dict[str, Any]] = None,
) -> Tuple[str, dict]:
    """Return ('heading'|'blockquote'|'codeBlock'|'image'|'shapeBlock'|'paragraph', block_dict)."""
    # Check if paragraph contains only image node(s) or a single shapeBlock node
    if inline_nodes and all(n.get('type') == 'shapeBlock' for n in inline_nodes):
        if len(inline_nodes) == 1:
            return 'shapeBlock', inline_nodes[0]
    if inline_nodes and all(n.get('type') == 'image' for n in inline_nodes):
        if len(inline_nodes) == 1:
            return 'image', inline_nodes[0]

    def _copy_heading_attrs(base: Dict[str, Any]) -> Dict[str, Any]:
        for k in ('textAlign', 'leftIndent', 'firstLineIndent', 'tabStops'):
            if k in para_attrs:
                base[k] = para_attrs[k]
        return base

    sn = (style_name or '').strip().lower()
    m_h = re.match(r'^heading\s*([1-6])$', sn)
    if m_h:
        level = int(m_h.group(1))
        h_attrs = _copy_heading_attrs({'level': level})
        blk: Dict[str, Any] = {'type': 'heading', 'attrs': h_attrs}
        if inline_nodes:
            blk['content'] = inline_nodes
        return 'heading', blk

    if sn == 'title':
        h_attrs = _copy_heading_attrs({'level': 1})
        blk = {'type': 'heading', 'attrs': h_attrs}
        if inline_nodes:
            blk['content'] = inline_nodes
        return 'heading', blk

    if sn == 'subtitle':
        h_attrs = _copy_heading_attrs({'level': 2})
        blk = {'type': 'heading', 'attrs': h_attrs}
        if inline_nodes:
            blk['content'] = inline_nodes
        return 'heading', blk

    if sn in ('quote', 'intensequote', 'intense quote', 'blocktext', 'block text'):
        p_blk: Dict[str, Any] = {'type': 'paragraph'}
        if para_attrs:
            p_blk['attrs'] = para_attrs
        if inline_nodes:
            p_blk['content'] = inline_nodes
        return 'blockquote', p_blk

    if sn in ('code', 'htmlcode', 'sourcecode', 'macrotext', 'verbatim'):
        plain = ''.join(
            n.get('text', '') if n.get('type') == 'text' else ('\n' if n.get('type') == 'hardBreak' else '')
            for n in inline_nodes
        )
        cb: Dict[str, Any] = {'type': 'codeBlock', 'attrs': {'language': ''}}
        if plain:
            cb['content'] = [{'type': 'text', 'text': plain}]
        return 'codeBlock', cb

    hints = para_hints or {}
    text_nodes = [n for n in inline_nodes if n.get('type') == 'text']
    shd_fill = hints.get('shd_fill', '')
    all_code_runs = bool(text_nodes) and all(
        any(m.get('type') == 'code' for m in (n.get('marks') or ()))
        for n in text_nodes
    )
    if shd_fill and (
        all_code_runs
        or (not text_nodes and (hints.get('mono_font') or shd_fill in ('f4f4f4', 'f1f5f9')))
    ):
        plain = ''.join(
            n.get('text', '') if n.get('type') == 'text' else ('\n' if n.get('type') == 'hardBreak' else '')
            for n in inline_nodes
        )
        cb = {'type': 'codeBlock', 'attrs': {'language': ''}}
        if plain:
            cb['content'] = [{'type': 'text', 'text': plain}]
        return 'codeBlock', cb

    if hints.get('left_border'):
        left_bdr_color = hints.get('left_border_color', '')
        all_italic = bool(text_nodes) and all(
            any(m.get('type') == 'italic' for m in (n.get('marks') or ()))
            for n in text_nodes
        )
        if (
            left_bdr_color in ('2563eb', '6366f1')
            or all_italic
            or not text_nodes
            or hints.get('left_indent', 0) > 0
        ):
            p_blk = {'type': 'paragraph'}
            if para_attrs:
                p_blk['attrs'] = para_attrs
            if inline_nodes:
                p_blk['content'] = inline_nodes
            return 'blockquote', p_blk

    bot_bdr = hints.get('bottom_border')
    if bot_bdr and not inline_nodes and isinstance(bot_bdr, dict):
        bval = bot_bdr.get('val', 'single')
        bsz = int(bot_bdr.get('sz') or 4)
        bcol = bot_bdr.get('color', '')
        is_styled_rule = (
            bval in ('double', 'dashed', 'dotted', 'dashsmallgap', 'dotdash', 'thick')
            or bsz >= 12
            or (bcol and bcol not in ('auto', 'cccccc', 'd1d5db', 'e5e7eb'))
        )
        if is_styled_rule:
            sstyle = 'solid'
            if bval == 'double':
                sstyle = 'double'
            elif 'dot' in bval and 'dash' not in bval:
                sstyle = 'dotted'
            elif 'dash' in bval:
                sstyle = 'dashed'
            sw = max(1, min(6, round(bsz / 6.0)))
            scol = _normalize_hex(bcol) or 'currentColor'
            return 'shapeBlock', {
                'type': 'shapeBlock',
                'attrs': normalize_shape_attrs({
                    'shapeType': 'hline',
                    'width': 520,
                    'height': 18,
                    'strokeColor': scol,
                    'strokeWidth': sw,
                    'strokeStyle': sstyle,
                    'align': para_attrs.get('textAlign') or 'center',
                    'wrap': 'block',
                }),
            }

    p_blk = {'type': 'paragraph'}
    if para_attrs:
        p_blk['attrs'] = para_attrs
    if inline_nodes:
        p_blk['content'] = inline_nodes
    return 'paragraph', p_blk


def _parse_table_element(
    tbl_el: etree._Element,
    zf: zipfile.ZipFile,
    names: set,
    rels: Dict[str, Dict[str, str]],
    numbering: Dict[str, Dict[int, str]],
    styles: Dict[str, str],
    cid_to_thread: Dict[str, str],
    active_comments: List[str],
    style_num_prs: Optional[Dict[str, Tuple[str, int]]] = None,
    notes_ctx: Optional[dict] = None,
) -> dict:
    grid_widths_px: List[int] = []
    tbl_grid = tbl_el.find(_wtag('tblGrid'))
    if tbl_grid is not None:
        for gc in tbl_grid.findall(_wtag('gridCol')):
            w_tw = _safe_int(gc.get(_wtag('w')))
            grid_widths_px.append(max(16, int(round(w_tw / 15.0))) if (w_tw and w_tw > 0) else 0)

    tr_els = tbl_el.findall(_wtag('tr'))
    # First pass: inspect cell coordinates and vMerge spans
    row_grid_cells: List[List[dict]] = []
    # Map (row_idx, col_idx) -> cell descriptor dict in row_grid_cells
    coord_map: Dict[Tuple[int, int], dict] = {}

    for r_idx, tr in enumerate(tr_els):
        tr_pr = tr.find(_wtag('trPr'))
        is_header_row = tr_pr is not None and tr_pr.find(_wtag('tblHeader')) is not None
        row_cells: List[dict] = []
        col_idx = 0

        for tc in tr.findall(_wtag('tc')):
            tc_pr = tc.find(_wtag('tcPr'))
            colspan = 1
            vmerge_val: Optional[str] = None
            bg_color: Optional[str] = None
            tc_w_px: Optional[int] = None
            cell_borders: Optional[Dict[str, Dict[str, Any]]] = None

            if tc_pr is not None:
                gs = tc_pr.find(_wtag('gridSpan'))
                if gs is not None:
                    colspan = max(1, _safe_int(gs.get(_wtag('val')), 1) or 1)
                vm = tc_pr.find(_wtag('vMerge'))
                if vm is not None:
                    vmerge_val = (vm.get(_wtag('val')) or 'continue').strip().lower()
                shd = tc_pr.find(_wtag('shd'))
                if shd is not None:
                    fill = (shd.get(_wtag('fill')) or '').strip()
                    if fill and fill.lower() not in ('auto', 'clear'):
                        bg_color = _normalize_hex(fill)
                tc_w = tc_pr.find(_wtag('tcW'))
                if tc_w is not None:
                    tc_w_type = (tc_w.get(_wtag('type')) or 'dxa').strip().lower()
                    if tc_w_type in ('', 'dxa'):
                        w_tw = _safe_int(tc_w.get(_wtag('w')))
                        if w_tw and w_tw > 0:
                            tc_w_px = max(16, int(round(w_tw / 15.0)))
                tc_bdr = tc_pr.find(_wtag('tcBorders'))
                if tc_bdr is not None:
                    parsed_bdr: Dict[str, Dict[str, Any]] = {}
                    for edge in ('top', 'bottom', 'left', 'right'):
                        e_el = tc_bdr.find(_wtag(edge))
                        if e_el is None:
                            continue
                        ed: Dict[str, Any] = {}
                        b_val = (e_el.get(_wtag('val')) or '').strip()
                        b_sz = _safe_int(e_el.get(_wtag('sz')))
                        b_col = (e_el.get(_wtag('color')) or '').strip()
                        if b_val:
                            ed['val'] = b_val
                        if b_sz is not None:
                            ed['sz'] = b_sz
                        if b_col:
                            ed['color'] = b_col
                        if ed:
                            parsed_bdr[edge] = ed
                    if parsed_bdr:
                        cell_borders = parsed_bdr

            colwidth: Optional[List[int]] = None
            grid_slice = grid_widths_px[col_idx:col_idx + colspan]
            if colspan == 1:
                if tc_w_px:
                    colwidth = [tc_w_px]
                elif len(grid_slice) == 1 and grid_slice[0] > 0:
                    colwidth = [grid_slice[0]]
            else:
                if len(grid_slice) == colspan and all(w > 0 for w in grid_slice):
                    colwidth = list(grid_slice)
                elif tc_w_px:
                    base = max(16, tc_w_px // colspan)
                    rem = max(0, tc_w_px - base * colspan)
                    colwidth = [base + (1 if i < rem else 0) for i in range(colspan)]

            cell_desc = {
                'r_idx': r_idx,
                'col_idx': col_idx,
                'colspan': colspan,
                'rowspan': 1,
                'vmerge': vmerge_val,
                'is_continue': (vmerge_val is not None and vmerge_val != 'restart'),
                'is_header': is_header_row,
                'bg': bg_color,
                'colwidth': colwidth,
                'cell_borders': cell_borders,
                'tc': tc,
            }
            coord_map[(r_idx, col_idx)] = cell_desc
            row_cells.append(cell_desc)
            col_idx += colspan
        row_grid_cells.append(row_cells)

    # Resolve vertical merge rowspans
    num_rows = len(row_grid_cells)
    for r_idx in range(num_rows):
        for cell_desc in row_grid_cells[r_idx]:
            if cell_desc['vmerge'] == 'restart':
                c_idx = cell_desc['col_idx']
                span = 1
                nr = r_idx + 1
                while nr < num_rows:
                    below = coord_map.get((nr, c_idx))
                    if below is not None and below['is_continue']:
                        span += 1
                        nr += 1
                    else:
                        break
                cell_desc['rowspan'] = span

    pm_rows: List[dict] = []
    for row_cells in row_grid_cells:
        pm_cells: List[dict] = []
        for cell_desc in row_cells:
            if cell_desc['is_continue']:
                continue
            cell_blocks = _parse_block_children(
                cell_desc['tc'],
                zf,
                names,
                rels,
                numbering,
                styles,
                cid_to_thread,
                active_comments,
                style_num_prs=style_num_prs,
                notes_ctx=notes_ctx,
            )
            if not cell_blocks:
                cell_blocks = [{'type': 'paragraph'}]
            cell_attrs: Dict[str, Any] = {}
            if cell_desc['colspan'] > 1:
                cell_attrs['colspan'] = cell_desc['colspan']
            if cell_desc['rowspan'] > 1:
                cell_attrs['rowspan'] = cell_desc['rowspan']
            if cell_desc['bg']:
                cell_attrs['backgroundColor'] = cell_desc['bg']
            if cell_desc.get('colwidth'):
                cell_attrs['colwidth'] = cell_desc['colwidth']
            if cell_desc.get('cell_borders'):
                cell_attrs['cellBorders'] = cell_desc['cell_borders']

            pm_cell: Dict[str, Any] = {
                'type': 'tableHeader' if cell_desc['is_header'] else 'tableCell',
                'content': cell_blocks,
            }
            if cell_attrs:
                pm_cell['attrs'] = cell_attrs
            pm_cells.append(pm_cell)

        if pm_cells:
            pm_rows.append({'type': 'tableRow', 'content': pm_cells})

    # Infer tableStyle from w:tblPr -> w:tblBorders and row 0 cell shading
    tbl_pr = tbl_el.find(_wtag('tblPr'))
    tbl_style_val = ''
    tbl_borders = None
    if tbl_pr is not None:
        ts_el = tbl_pr.find(_wtag('tblStyle'))
        if ts_el is not None:
            tbl_style_val = (ts_el.get(_wtag('val')) or '').strip().lower()
        tbl_borders = tbl_pr.find(_wtag('tblBorders'))

    b_vals: Dict[str, str] = {}
    b_colors: Dict[str, str] = {}
    if tbl_borders is not None:
        for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            e_el = tbl_borders.find(_wtag(edge))
            if e_el is not None:
                b_vals[edge] = (e_el.get(_wtag('val')) or '').strip().lower()
                b_colors[edge] = (e_el.get(_wtag('color')) or '').strip().lower()

    row0_bgs = [c['bg'] for c in (row_grid_cells[0] if row_grid_cells else []) if c.get('bg')]
    no_vert_borders = (
        tbl_borders is not None
        and all(b_vals.get(e) in ('none', 'nil') for e in ('left', 'right', 'insideV'))
    )
    active_colors = [
        b_colors.get(e, '')
        for e, v in b_vals.items()
        if v and v not in ('none', 'nil')
    ]

    if no_vert_borders and (
        b_vals.get('insideH') in ('none', 'nil')
        or (
            b_vals.get('insideH') is None
            and b_vals.get('top') == 'single'
            and b_vals.get('bottom') == 'single'
        )
    ):
        inferred_style = 'apa'
    elif row0_bgs and any(_hex_luma(bg) < 145.0 for bg in row0_bgs):
        inferred_style = 'accent-header'
    elif no_vert_borders and b_vals.get('insideH') == 'single':
        inferred_style = 'striped'
    elif not row0_bgs and (
        (
            tbl_borders is not None
            and active_colors
            and all(c in ('000000', 'auto', '') for c in active_colors)
        )
        or (tbl_borders is None and tbl_style_val in ('tablegrid', 'table grid'))
    ):
        inferred_style = 'word-grid'
    else:
        inferred_style = 'modern'

    # Strip auto-generated built-in table style shading from cell backgroundColor
    # so dark mode stays legible and switching table styles works later.
    accent_hdr_bg = None
    if inferred_style == 'accent-header' and active_colors:
        for hdr_bg in row0_bgs:
            norm_hdr = _normalize_hex(hdr_bg)
            if not norm_hdr:
                continue
            expected_border = _blend_hex_with_white(norm_hdr, 0.70).lower()
            if all(c == expected_border for c in active_colors):
                accent_hdr_bg = norm_hdr.lower()
                break

    for r_i, pm_row in enumerate(pm_rows):
        for pm_cell in pm_row.get('content') or []:
            c_attrs = pm_cell.get('attrs')
            if not isinstance(c_attrs, dict) or not c_attrs.get('backgroundColor'):
                continue
            bg = str(c_attrs['backgroundColor']).lower()
            is_builtin = False
            if inferred_style == 'modern' and r_i == 0 and bg == '#f1f5f9':
                is_builtin = True
            elif inferred_style == 'striped' and (
                (r_i == 0 and bg == '#e2e8f0') or (r_i > 0 and r_i % 2 == 1 and bg == '#f8fafc')
            ):
                is_builtin = True
            elif inferred_style == 'accent-header' and accent_hdr_bg is not None:
                if r_i == 0 and bg == accent_hdr_bg:
                    is_builtin = True
                elif r_i > 0 and bg == '#' + _blend_hex_with_white(accent_hdr_bg, 0.90).lower():
                    is_builtin = True
            if is_builtin:
                c_attrs.pop('backgroundColor', None)
                if not c_attrs:
                    pm_cell.pop('attrs', None)

    return {'type': 'table', 'attrs': {'tableStyle': inferred_style}, 'content': pm_rows}


def _is_toc_sdt(sdt_el: etree._Element) -> bool:
    """Return True if a <w:sdt> represents a Table of Contents block."""
    sdt_pr = sdt_el.find(_wtag('sdtPr'))
    if sdt_pr is not None:
        for gal in sdt_pr.findall(f'.//{_wtag("docPartGallery")}'):
            if (gal.get(_wtag('val')) or '').strip().lower() == 'table of contents':
                return True
    sdt_content = sdt_el.find(_wtag('sdtContent'))
    search_root = sdt_content if sdt_content is not None else sdt_el
    for instr in search_root.findall(f'.//{_wtag("instrText")}'):
        if re.search(r'(?:^|\s)TOC(?:\s|$)', instr.text or '', re.IGNORECASE):
            return True
    for flds in search_root.findall(f'.//{_wtag("fldSimple")}'):
        if re.search(r'(?:^|\s)TOC(?:\s|$)', flds.get(_wtag('instr')) or '', re.IGNORECASE):
            return True
    return False


def _parse_toc_sdt(sdt_el: etree._Element, styles: Dict[str, str]) -> dict:
    """Parse a Table of Contents <w:sdt> element into a ProseMirror ``tocBlock`` node."""
    sdt_content = sdt_el.find(_wtag('sdtContent'))
    container = sdt_content if sdt_content is not None else sdt_el

    title = 'Table of Contents'
    max_level = 3
    entries: List[dict] = []

    for instr in container.findall(f'.//{_wtag("instrText")}'):
        m_lvl = re.search(r'\\o\s*["\']?\d+-(\d+)["\']?', instr.text or '')
        if m_lvl:
            max_level = max(1, min(6, int(m_lvl.group(1))))
    for flds in container.findall(f'.//{_wtag("fldSimple")}'):
        m_lvl = re.search(r'\\o\s*["\']?\d+-(\d+)["\']?', flds.get(_wtag('instr')) or '')
        if m_lvl:
            max_level = max(1, min(6, int(m_lvl.group(1))))

    in_toc_field = False
    in_toc_result = False
    toc_instr_buf = ''
    saw_title = False

    for p_el in container.findall(f'.//{_wtag("p")}'):
        ppr = p_el.find(_wtag('pPr'))
        style_id = None
        left_tw = 0
        if ppr is not None:
            ps = ppr.find(_wtag('pStyle'))
            if ps is not None:
                style_id = ps.get(_wtag('val'))
            ind = ppr.find(_wtag('ind'))
            if ind is not None:
                left_tw = _safe_int(ind.get(_wtag('left')) or ind.get(_wtag('start')), 0) or 0
        style_name = (styles.get(style_id or '', style_id or '') or '').strip().lower()

        toc_lvl_match = re.match(r'^toc\s*([1-9])$', style_name)
        is_toc_heading = style_name in ('toc heading', 'tocheading')

        nested_stack: List[Dict[str, Any]] = []
        text_parts: List[str] = []
        p_had_toc_result = in_toc_result

        for el in p_el.iter():
            tag = el.tag
            if tag == _wtag('fldChar'):
                ftype = (el.get(_wtag('fldCharType')) or '').lower()
                if ftype == 'begin':
                    if not in_toc_field:
                        in_toc_field = True
                        in_toc_result = False
                        toc_instr_buf = ''
                    else:
                        nested_stack.append({'instr': '', 'in_result': False, 'skip_result': False})
                elif ftype == 'separate':
                    if nested_stack:
                        top = nested_stack[-1]
                        top['in_result'] = True
                        if re.match(r'^\s*PAGEREF\b', top['instr'], re.IGNORECASE):
                            top['skip_result'] = True
                    elif in_toc_field:
                        in_toc_result = True
                        p_had_toc_result = True
                        m_lvl = re.search(r'\\o\s*["\']?\d+-(\d+)["\']?', toc_instr_buf)
                        if m_lvl:
                            max_level = max(1, min(6, int(m_lvl.group(1))))
                elif ftype == 'end':
                    if nested_stack:
                        nested_stack.pop()
                    elif in_toc_field:
                        in_toc_field = False
                        in_toc_result = False
                        toc_instr_buf = ''
            elif tag == _wtag('instrText'):
                txt = el.text or ''
                if nested_stack and not nested_stack[-1]['in_result']:
                    nested_stack[-1]['instr'] += txt
                elif in_toc_field and not in_toc_result:
                    toc_instr_buf += txt
            elif tag == _wtag('t'):
                if nested_stack:
                    if nested_stack[-1]['in_result'] and not nested_stack[-1]['skip_result']:
                        text_parts.append(el.text or '')
                elif not in_toc_field or in_toc_result:
                    text_parts.append(el.text or '')
            elif tag == _wtag('tab'):
                if not nested_stack and (not in_toc_field or in_toc_result):
                    text_parts.append('\t')

        raw_line = ''.join(text_parts)
        if '\t' in raw_line:
            raw_line = re.sub(r'\t+\d*\s*$', '', raw_line)
        line_text = ' '.join(raw_line.split()).strip()
        if not line_text:
            continue

        if is_toc_heading or (not p_had_toc_result and not toc_lvl_match and not saw_title and not entries):
            title = line_text
            saw_title = True
            continue

        if toc_lvl_match:
            lvl = max(1, min(6, int(toc_lvl_match.group(1))))
        elif left_tw > 0:
            lvl = max(1, min(6, (left_tw // 240) + 1))
        else:
            lvl = 1
        entries.append({'level': lvl, 'text': line_text, 'pos': 0})

    return {
        'type': 'tocBlock',
        'attrs': {
            'title': title,
            'maxLevel': max_level,
            'entries': entries,
        },
    }


def _iter_block_children(container: etree._Element):
    """Yield direct block-level elements, recursively unwrapping non-TOC <w:sdt><w:sdtContent>."""
    for child in container:
        tag = child.tag
        if tag == _wtag('sdt'):
            if _is_toc_sdt(child):
                yield child
                continue
            sdt_content = child.find(_wtag('sdtContent'))
            if sdt_content is not None:
                yield from _iter_block_children(sdt_content)
        elif tag == _wtag('sdtContent'):
            yield from _iter_block_children(child)
        else:
            yield child


def _parse_block_children(
    container: etree._Element,
    zf: zipfile.ZipFile,
    names: set,
    rels: Dict[str, Dict[str, str]],
    numbering: Dict[str, Dict[int, str]],
    styles: Dict[str, str],
    cid_to_thread: Dict[str, str],
    active_comments: List[str],
    section_orients: Optional[List[Optional[str]]] = None,
    style_num_prs: Optional[Dict[str, Tuple[str, int]]] = None,
    section_cols: Optional[List[int]] = None,
    notes_ctx: Optional[dict] = None,
) -> List[dict]:
    blocks: List[dict] = []
    # Stack of active nested lists: [(list_type, ilvl, list_node)]
    list_stack: List[Tuple[str, int, dict]] = []
    active_bq: Optional[dict] = None
    active_code: Optional[dict] = None
    sect_idx = [0]
    last_orient = ['portrait']
    pending_bookmarks: List[str] = []
    cap_auto_counter = [1]
    cap_label_counters: Dict[str, int] = {}

    def _next_section_attrs(fallback: str) -> Dict[str, Any]:
        idx = sect_idx[0]
        sect_idx[0] += 1
        raw_orient = (
            (section_orients[idx + 1] or None)
            if section_orients and (idx + 1) < len(section_orients)
            else None
        )
        orient = raw_orient or (fallback or None) or last_orient[0] or 'portrait'
        last_orient[0] = orient
        cols = (
            section_cols[idx + 1]
            if section_cols and (idx + 1) < len(section_cols)
            else 1
        )
        return {'orientation': orient, 'columns': cols, 'breakType': 'nextPage'}

    def _flush_lists():
        list_stack.clear()

    def _flush_bq():
        nonlocal active_bq
        active_bq = None

    def _flush_code():
        nonlocal active_code
        active_code = None

    def _push_list_item(list_type: str, ilvl: int, p_block: dict):
        # Pop deeper levels
        while list_stack and list_stack[-1][1] > ilvl:
            list_stack.pop()

        # If same level but different list_type, replace
        if list_stack and list_stack[-1][1] == ilvl and list_stack[-1][0] != list_type:
            list_stack.pop()

        if not list_stack or list_stack[-1][1] < ilvl:
            new_list: Dict[str, Any] = {'type': list_type, 'content': []}
            if list_stack and list_stack[-1][2]['content']:
                # Attach nested list inside last listItem of parent list
                parent_item = list_stack[-1][2]['content'][-1]
                parent_item['content'].append(new_list)
            else:
                blocks.append(new_list)
            list_stack.append((list_type, ilvl, new_list))

        item_node = {'type': 'listItem', 'content': [p_block]}
        list_stack[-1][2]['content'].append(item_node)

    for child in _iter_block_children(container):
        tag = child.tag
        if tag == _wtag('commentRangeStart'):
            cid = child.get(_wtag('id'))
            tid = cid_to_thread.get(cid or '')
            if tid and tid not in active_comments:
                active_comments.append(tid)
            continue

        if tag == _wtag('commentRangeEnd'):
            cid = child.get(_wtag('id'))
            tid = cid_to_thread.get(cid or '')
            if tid and tid in active_comments:
                active_comments.remove(tid)
            continue

        if tag == _wtag('bookmarkStart'):
            bname = (child.get(_wtag('name')) or '').strip()
            if bname and not bname.startswith('_') and bname not in pending_bookmarks:
                pending_bookmarks.append(bname)
            continue

        if tag == _wtag('bookmarkEnd'):
            pending_bookmarks.clear()
            continue

        if tag == _wtag('sdt'):
            pending_bookmarks.clear()
            _flush_lists()
            _flush_bq()
            _flush_code()
            blocks.append(_parse_toc_sdt(child, styles))
            continue

        if tag == _wtag('tbl'):
            pending_bookmarks.clear()
            _flush_lists()
            _flush_bq()
            _flush_code()
            blocks.append(
                _parse_table_element(
                    child, zf, names, rels, numbering, styles, cid_to_thread, active_comments,
                    style_num_prs=style_num_prs,
                    notes_ctx=notes_ctx,
                )
            )
            continue

        if tag != _wtag('p'):
            continue

        para_bookmarks: List[str] = list(pending_bookmarks)
        pending_bookmarks.clear()
        for bm_el in child.findall(f'.//{_wtag("bookmarkStart")}'):
            bname = (bm_el.get(_wtag('name')) or '').strip()
            if bname and not bname.startswith('_') and bname not in para_bookmarks:
                para_bookmarks.append(bname)

        para_attrs, style_id, num_info, sect_break_orient = _extract_para_attrs(child)
        para_hints = _extract_para_format_hints(child)
        style_name = styles.get(style_id or '', style_id or '')
        if num_info is None and style_id and style_num_prs and style_id in style_num_prs:
            num_info = style_num_prs[style_id]
        elif num_info is None and style_name:
            sn_l = style_name.lower()
            if sn_l.startswith('list bullet') or sn_l.startswith('list number'):
                num_info = ('__style__', 0)
        seq_infos: List[Tuple[str, Optional[int]]] = []
        segments = _parse_paragraph_segments(
            child,
            zf,
            names,
            rels,
            cid_to_thread,
            active_comments,
            para_attrs.get('textAlign'),
            seq_infos_out=seq_infos,
            notes_ctx=notes_ctx,
        )

        # Check if this paragraph is a list item
        if num_info is not None:
            _flush_bq()
            _flush_code()
            for ik in ('leftIndent', 'firstLineIndent', 'tabStops'):
                para_attrs.pop(ik, None)
            num_id, ilvl = num_info
            list_type = numbering.get(num_id, {}).get(ilvl)
            if not list_type:
                sn_l = style_name.lower()
                list_type = 'orderedList' if 'number' in sn_l else 'bulletList'
            for seg_idx, seg in enumerate(segments):
                if seg_idx > 0:
                    _flush_lists()
                    blocks.append({'type': 'pageBreak'})
                p_blk: Dict[str, Any] = {'type': 'paragraph'}
                if para_attrs:
                    p_blk['attrs'] = dict(para_attrs)
                if seg:
                    p_blk['content'] = seg
                if seg_idx == 0:
                    _push_list_item(list_type, ilvl, p_blk)
                else:
                    blocks.append(p_blk)
            if sect_break_orient is not None:
                _flush_lists()
                blocks.append({
                    'type': 'sectionBreak',
                    'attrs': _next_section_attrs(sect_break_orient),
                })
            continue

        _flush_lists()

        for seg_idx, seg in enumerate(segments):
            if seg_idx > 0:
                _flush_bq()
                _flush_code()
                blocks.append({'type': 'pageBreak'})

            # If this was an empty paragraph whose only purpose was a page break or sectPr break
            if not seg and (len(segments) > 1 or sect_break_orient is not None):
                continue

            if seg_idx == 0:
                cap_blk = _try_make_caption_block(
                    seg, style_name, seq_infos, para_bookmarks, cap_auto_counter, cap_label_counters
                )
                if cap_blk is not None:
                    _flush_bq()
                    _flush_code()
                    blocks.append(cap_blk)
                    continue

            kind, blk = _make_paragraph_or_image_blocks(
                seg, dict(para_attrs), style_name, para_hints=para_hints
            )
            if kind == 'blockquote':
                _flush_code()
                if active_bq is None:
                    active_bq = {'type': 'blockquote', 'content': [blk]}
                    blocks.append(active_bq)
                else:
                    active_bq['content'].append(blk)
            elif kind == 'codeBlock':
                _flush_bq()
                txt = ''.join(n.get('text', '') for n in blk.get('content', []))
                if active_code is None:
                    active_code = blk
                    blocks.append(active_code)
                else:
                    prev_txt = ''.join(n.get('text', '') for n in active_code.get('content', []))
                    combined = f'{prev_txt}\n{txt}' if prev_txt or txt else ''
                    if combined:
                        active_code['content'] = [{'type': 'text', 'text': combined}]
            else:
                _flush_bq()
                _flush_code()
                # Skip visual caption paragraph immediately following an image that already carried it via docPr
                if (
                    kind == 'paragraph'
                    and blocks
                    and blocks[-1].get('type') == 'image'
                    and (blocks[-1].get('attrs') or {}).get('caption')
                ):
                    img_cap = str(blocks[-1]['attrs']['caption']).strip()
                    p_nodes = blk.get('content') or []
                    p_text = ''.join(n.get('text', '') for n in p_nodes if n.get('type') == 'text').strip()
                    text_runs = [n for n in p_nodes if n.get('type') == 'text']
                    all_italic_cap = bool(text_runs) and all(
                        any(m.get('type') == 'italic' for m in (n.get('marks') or ()))
                        for n in text_runs
                    )
                    if p_text == img_cap and all_italic_cap:
                        continue
                blocks.append(blk)

        if sect_break_orient is not None:
            _flush_bq()
            _flush_code()
            blocks.append({
                'type': 'sectionBreak',
                'attrs': _next_section_attrs(sect_break_orient),
            })

    return blocks


def docx_to_prosemirror(docx_path: str) -> dict:
    """Parse a .docx file into {'doc': ProseMirror doc, 'comments': threads, 'page_setup': setup_dict}."""
    if not docx_path or not os.path.isfile(docx_path):
        raise FileNotFoundError(f'DOCX file not found: {docx_path}')

    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    comments = comments_manager.extract_docx_comments(docx_path)

    with zipfile.ZipFile(docx_path, 'r') as zf:
        names = set(zf.namelist())
        if 'word/document.xml' not in names:
            raise ValueError(f'Invalid DOCX archive (missing word/document.xml): {docx_path}')

        doc_root = etree.fromstring(zf.read('word/document.xml'), parser)
        rels = _parse_rels(zf, names, parser)
        numbering = _parse_numbering(zf, names, parser)
        styles = _parse_styles(zf, names, parser)
        style_num_prs = _parse_style_num_prs(zf, names, parser)
        cid_to_thread = _build_cid_to_thread_id(zf, names, parser, doc_root)

        body = doc_root.find(_wtag('body'))
        page_setup = _parse_page_setup(zf, names, parser, body, rels)
        section_orients = _collect_body_sect_orients(body)
        section_cols = _collect_body_sect_cols(body)

        footnotes_map = _parse_notes_xml(zf, names, parser, 'word/footnotes.xml', 'footnote')
        endnotes_map = _parse_notes_xml(zf, names, parser, 'word/endnotes.xml', 'endnote')
        notes_ctx = {
            'footnotes': footnotes_map,
            'endnotes': endnotes_map,
            'fn_seq': [0],
            'en_seq': [0],
        }

        active_comments: List[str] = []
        blocks: List[dict] = []
        if body is not None:
            blocks = _parse_block_children(
                body, zf, names, rels, numbering, styles, cid_to_thread, active_comments,
                section_orients=section_orients,
                style_num_prs=style_num_prs,
                section_cols=section_cols,
                notes_ctx=notes_ctx,
            )

    if not blocks:
        blocks = [{'type': 'paragraph'}]

    return {
        'doc': {'type': 'doc', 'content': blocks},
        'comments': comments,
        'page_setup': page_setup,
    }


# ---------------------------------------------------------------------------
# ProseMirror -> DOCX Helpers
# ---------------------------------------------------------------------------

def _apply_page_setup_to_sectpr(
    sect_pr,
    page_setup: dict,
    orientation_override: Optional[str] = None,
    columns_override: Optional[int] = None,
    apply_title_pg: bool = False,
) -> float:
    """Apply ``page_setup`` geometry, margins, columns, and titlePg to a ``CT_SectPr`` element."""
    ps_raw = str(page_setup.get('page_size') or 'Letter').strip().lower()
    ps_name = _PAGE_SIZE_CANON.get(ps_raw, 'Letter')
    w_in, h_in = PAGE_DIMENSIONS.get(ps_name, (8.5, 11.0))

    mg_raw = str(page_setup.get('margin') or 'Normal').strip().lower()
    mg_name = _MARGIN_CANON.get(mg_raw, 'Normal')
    m_in = MARGIN_INCHES.get(mg_name, 1.0)

    def margin(side):
        try:
            return max(0.25, min(4.0, float(page_setup.get(f'margin_{side}_in'))))
        except (TypeError, ValueError):
            return m_in

    left_in, right_in = margin('left'), margin('right')
    top_in, bottom_in = margin('top'), margin('bottom')

    raw_ori = orientation_override or page_setup.get('orientation') or 'portrait'
    orient = 'landscape' if str(raw_ori).strip().lower() == 'landscape' else 'portrait'

    if orient == 'landscape':
        sect_pr.orientation = WD_ORIENT.LANDSCAPE
        eff_w, eff_h = max(w_in, h_in), min(w_in, h_in)
    else:
        sect_pr.orientation = WD_ORIENT.PORTRAIT
        eff_w, eff_h = min(w_in, h_in), max(w_in, h_in)

    sect_pr.page_width = Inches(eff_w)
    sect_pr.page_height = Inches(eff_h)
    sect_pr.header = Inches(min(0.3, top_in * 0.35))
    sect_pr.footer = Inches(min(0.3, bottom_in * 0.35))
    sect_pr.top_margin = Inches(top_in)
    sect_pr.bottom_margin = Inches(bottom_in)
    sect_pr.left_margin = Inches(left_in)
    sect_pr.right_margin = Inches(right_in)

    raw_cols = columns_override if columns_override is not None else page_setup.get('columns')
    try:
        cols = max(1, min(3, int(raw_cols or 1)))
    except (TypeError, ValueError):
        cols = 1

    for existing in sect_pr.findall(qn('w:cols')):
        sect_pr.remove(existing)
    if cols > 1:
        cols_el = OxmlElement('w:cols')
        cols_el.set(qn('w:num'), str(cols))
        cols_el.set(qn('w:space'), '720')
        if hasattr(sect_pr, 'insert_element_before'):
            sect_pr.insert_element_before(
                cols_el,
                'w:formProt', 'w:vAlign', 'w:noEndnote', 'w:titlePg',
                'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid',
                'w:printerSettings', 'w:sectPrChange',
            )
        else:
            sect_pr.append(cols_el)

    if apply_title_pg:
        sect_pr.titlePg_val = bool(page_setup.get('different_first_page', False))
    else:
        sect_pr.titlePg_val = False

    return max(1.0, eff_w - left_in - right_in)


def _configure_docx_section(
    section,
    page_setup: dict,
    orientation_override: Optional[str] = None,
    columns_override: Optional[int] = None,
    apply_title_pg: bool = False,
):
    return _apply_page_setup_to_sectpr(
        section._sectPr,
        page_setup,
        orientation_override=orientation_override,
        columns_override=columns_override,
        apply_title_pg=apply_title_pg,
    )


def _append_ooxml_field(
    paragraph,
    field_name: str,
    default_value: str = '1',
    rpr: Optional[OxmlElement] = None,
):
    """Append a real Word OOXML field (e.g. PAGE, NUMPAGES, SEQ, REF) to paragraph."""
    p_el = paragraph._p
    val_str = str(default_value)
    for ftype in ('begin', 'separate', 'end'):
        if ftype == 'separate':
            r_instr = OxmlElement('w:r')
            instr = OxmlElement('w:instrText')
            instr.set(qn('xml:space'), 'preserve')
            instr.text = f' {field_name} '
            r_instr.append(instr)
            p_el.append(r_instr)

        r_fc = OxmlElement('w:r')
        fc = OxmlElement('w:fldChar')
        fc.set(qn('w:fldCharType'), ftype)
        r_fc.append(fc)
        p_el.append(r_fc)

        if ftype == 'separate':
            r_val = OxmlElement('w:r')
            if rpr is not None:
                r_val.append(copy.deepcopy(rpr))
            t_el = OxmlElement('w:t')
            if val_str != val_str.strip():
                t_el.set(qn('xml:space'), 'preserve')
            t_el.text = val_str
            r_val.append(t_el)
            p_el.append(r_val)


def _apply_header_footer(section, page_setup: dict):
    header_text = str(page_setup.get('header_text') or '').strip()
    footer_text = str(page_setup.get('footer_text') or '').strip()
    show_page_nums = bool(page_setup.get('show_page_numbers', True))

    if header_text:
        hp = section.header.paragraphs[0]
        hp.text = header_text
        hp.alignment = WD_ALIGN_PARAGRAPH.LEFT

    if footer_text or show_page_nums:
        fp = section.footer.paragraphs[0]
        fp.text = footer_text
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        if show_page_nums:
            # A right alignment tab follows the current section margin, including landscape pages.
            tab = OxmlElement('w:ptab')
            tab.set(qn('w:alignment'), 'right')
            tab.set(qn('w:relativeTo'), 'margin')
            tab.set(qn('w:leader'), 'none')
            fp.add_run()._r.append(tab)
            fp.add_run(' Page ')
            _append_ooxml_field(fp, 'PAGE')
            fp.add_run(' of ')
            _append_ooxml_field(fp, 'NUMPAGES')

    if page_setup.get('different_first_page'):
        fp_header = str(page_setup.get('first_page_header') or '').strip()
        fp_footer = str(page_setup.get('first_page_footer') or '').strip()
        if fp_header:
            fhp = section.first_page_header.paragraphs[0]
            fhp.text = fp_header
            fhp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        if fp_footer:
            ffp = section.first_page_footer.paragraphs[0]
            ffp.text = fp_footer
            ffp.alignment = WD_ALIGN_PARAGRAPH.LEFT


def _parse_rgb_color(hex_str: Optional[str]):
    norm = _normalize_hex(hex_str)
    if not norm:
        return None
    h = norm[1:]
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _parse_pt_size(val: Any) -> Optional[float]:
    if val is None:
        return None
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return max(6.0, min(72.0, float(val)))
    s = str(val).strip().lower()
    m = re.fullmatch(r'([0-9]+(?:\.[0-9]+)?)\s*(pt|px)?', s)
    if not m:
        return None
    num = float(m.group(1))
    unit = m.group(2) or 'pt'
    if unit == 'px':
        num = num * 0.75
    return max(6.0, min(72.0, num))


def _hex_to_wd_highlight(hex_str: Optional[str]):
    norm = _normalize_hex(hex_str)
    if not norm:
        return WD_COLOR_INDEX.YELLOW
    mapping = {
        '#fef08a': WD_COLOR_INDEX.YELLOW,
        '#fde047': WD_COLOR_INDEX.DARK_YELLOW,
        '#bbf7d0': WD_COLOR_INDEX.BRIGHT_GREEN,
        '#86efac': WD_COLOR_INDEX.GREEN,
        '#a5f3fc': WD_COLOR_INDEX.TURQUOISE,
        '#67e8f9': WD_COLOR_INDEX.TEAL,
        '#f5d0fe': WD_COLOR_INDEX.PINK,
        '#bfdbfe': WD_COLOR_INDEX.BLUE,
        '#93c5fd': WD_COLOR_INDEX.DARK_BLUE,
        '#fecaca': WD_COLOR_INDEX.RED,
        '#fca5a5': WD_COLOR_INDEX.DARK_RED,
        '#d1d5db': WD_COLOR_INDEX.GRAY_50,
        '#e5e7eb': WD_COLOR_INDEX.GRAY_25,
    }
    return mapping.get(norm, WD_COLOR_INDEX.YELLOW)


def _marks_to_style_dict(marks: List[dict]) -> Dict[str, Any]:
    st: Dict[str, Any] = {
        'bold': False,
        'italic': False,
        'underline': False,
        'strike': False,
        'code': False,
        'superscript': False,
        'subscript': False,
        'color': None,
        'fontFamily': None,
        'fontSize': None,
        'highlight': None,
        'href': None,
        'insertion': None,
        'deletion': None,
        'comments': [],
    }
    for m in marks or ():
        if not isinstance(m, dict):
            continue
        mtype = m.get('type')
        attrs = m.get('attrs') or {}
        if mtype == 'bold':
            st['bold'] = True
        elif mtype == 'italic':
            st['italic'] = True
        elif mtype == 'underline':
            st['underline'] = True
        elif mtype == 'strike':
            st['strike'] = True
        elif mtype == 'code':
            st['code'] = True
        elif mtype == 'superscript':
            st['superscript'] = True
        elif mtype == 'subscript':
            st['subscript'] = True
        elif mtype == 'textStyle':
            if attrs.get('color'):
                st['color'] = attrs['color']
            if attrs.get('fontFamily'):
                st['fontFamily'] = attrs['fontFamily']
            if attrs.get('fontSize'):
                st['fontSize'] = attrs['fontSize']
        elif mtype == 'highlight':
            st['highlight'] = attrs.get('color') or '#fef08a'
        elif mtype == 'link':
            if attrs.get('href'):
                st['href'] = str(attrs['href'])
        elif mtype == 'insertion':
            st['insertion'] = attrs
        elif mtype == 'deletion':
            st['deletion'] = attrs
        elif mtype == 'comment':
            cid = str(attrs.get('commentId') or '').strip()
            if cid and cid not in st['comments']:
                st['comments'].append(cid)
    return st


def _apply_style_to_run(run, st: Dict[str, Any], defaults: Optional[Dict[str, Any]] = None):
    defs = defaults or {}
    if st['bold'] or defs.get('bold'):
        run.bold = True
    if st['italic'] or defs.get('italic'):
        run.italic = True
    if st['underline'] or defs.get('underline'):
        run.underline = True
    if st['strike']:
        run.font.strike = True
    if st['superscript']:
        run.font.superscript = True
    if st['subscript']:
        run.font.subscript = True

    if st['code']:
        run.font.name = 'Consolas'
        run.font.size = Pt(9)
    else:
        fam = st['fontFamily'] or defs.get('fontFamily')
        if fam:
            run.font.name = fam
        pt = _parse_pt_size(st['fontSize'] or defs.get('fontSize'))
        if pt is not None:
            run.font.size = Pt(pt)

    rgb = _parse_rgb_color(st['color']) or defs.get('color_rgb') or _parse_rgb_color(defs.get('color'))
    if rgb is not None:
        run.font.color.rgb = rgb

    if st['highlight']:
        run.font.highlight_color = _hex_to_wd_highlight(st['highlight'])


def _build_ooxml_rpr(st: Dict[str, Any], defaults: Optional[Dict[str, Any]] = None) -> Optional[OxmlElement]:
    defs = defaults or {}
    rpr = OxmlElement('w:rPr')
    has_any = False

    fam = 'Consolas' if st['code'] else (st['fontFamily'] or defs.get('fontFamily'))
    if fam:
        rf = OxmlElement('w:rFonts')
        rf.set(qn('w:ascii'), fam)
        rf.set(qn('w:hAnsi'), fam)
        rpr.append(rf)
        has_any = True
    if st['bold'] or defs.get('bold'):
        rpr.append(OxmlElement('w:b'))
        has_any = True
    if st['italic'] or defs.get('italic'):
        rpr.append(OxmlElement('w:i'))
        has_any = True
    if st['strike']:
        rpr.append(OxmlElement('w:strike'))
        has_any = True
    norm_c = _normalize_hex(st['color'] or defs.get('color'))
    if norm_c:
        c_el = OxmlElement('w:color')
        c_el.set(qn('w:val'), norm_c[1:].upper())
        rpr.append(c_el)
        has_any = True
    pt = 9.0 if st['code'] else _parse_pt_size(st['fontSize'] or defs.get('fontSize'))
    if pt is not None:
        sz = OxmlElement('w:sz')
        sz.set(qn('w:val'), str(int(round(pt * 2))))
        rpr.append(sz)
        has_any = True
    if st['highlight']:
        wd_hl = _hex_to_wd_highlight(st['highlight'])
        hl_val = getattr(wd_hl, 'xml_value', None) or 'yellow'
        hl_el = OxmlElement('w:highlight')
        hl_el.set(qn('w:val'), hl_val)
        rpr.append(hl_el)
        has_any = True
    if st['underline'] or defs.get('underline'):
        u_el = OxmlElement('w:u')
        u_el.set(qn('w:val'), 'single')
        rpr.append(u_el)
        has_any = True
    if st['superscript']:
        va = OxmlElement('w:vertAlign')
        va.set(qn('w:val'), 'superscript')
        rpr.append(va)
        has_any = True
    elif st['subscript']:
        va = OxmlElement('w:vertAlign')
        va.set(qn('w:val'), 'subscript')
        rpr.append(va)
        has_any = True
    return rpr if has_any else None


def _append_tracked_change_run(
    paragraph,
    tag_name: str,
    text: str,
    tc_attrs: dict,
    st: Dict[str, Any],
    tc_counter: List[int],
    defaults: Optional[Dict[str, Any]] = None,
):
    wrapper = OxmlElement(f'w:{tag_name}')
    cid = tc_counter[0]
    tc_counter[0] += 1
    wrapper.set(qn('w:id'), str(cid))
    wrapper.set(qn('w:author'), str(tc_attrs.get('author') or 'Reviewer'))
    if tc_attrs.get('date'):
        wrapper.set(qn('w:date'), str(tc_attrs['date']))

    r_el = OxmlElement('w:r')
    rpr = _build_ooxml_rpr(st, defaults=defaults)
    if rpr is not None:
        r_el.append(rpr)

    text_tag = 'w:delText' if tag_name == 'del' else 'w:t'
    t_el = OxmlElement(text_tag)
    if text != text.strip():
        t_el.set(qn('xml:space'), 'preserve')
    t_el.text = text
    r_el.append(t_el)
    wrapper.append(r_el)
    paragraph._p.append(wrapper)


def _append_hyperlink_run(
    paragraph,
    href: str,
    text: str,
    st: Dict[str, Any],
    defaults: Optional[Dict[str, Any]] = None,
    existing_href_to_rid: Optional[Dict[str, str]] = None,
    tc_tag: Optional[str] = None,
    tc_attrs: Optional[dict] = None,
    tc_counter: Optional[List[int]] = None,
):
    hl = OxmlElement('w:hyperlink')
    if href.startswith('#'):
        hl.set(qn('w:anchor'), href[1:])
    elif existing_href_to_rid and href in existing_href_to_rid:
        hl.set(qn('r:id'), existing_href_to_rid[href])
    else:
        try:
            r_id = paragraph.part.relate_to(href, RT.HYPERLINK, is_external=True)
            hl.set(qn('r:id'), r_id)
        except Exception:
            if tc_tag and tc_attrs is not None and tc_counter is not None:
                _append_tracked_change_run(paragraph, tc_tag, text, tc_attrs, st, tc_counter, defaults)
            else:
                run = paragraph.add_run(f'{text} ({href})')
                _apply_style_to_run(run, st, defaults=defaults)
                run.underline = True
            return

    hl_st = dict(st)
    hl_st['underline'] = True
    if not hl_st['color']:
        hl_st['color'] = '#0066cc'

    r_el = OxmlElement('w:r')
    rpr = _build_ooxml_rpr(hl_st, defaults=defaults)
    if rpr is not None:
        r_el.append(rpr)
    text_tag = 'w:delText' if tc_tag == 'del' else 'w:t'
    t_el = OxmlElement(text_tag)
    if text != text.strip():
        t_el.set(qn('xml:space'), 'preserve')
    t_el.text = text
    r_el.append(t_el)

    if tc_tag and tc_attrs is not None and tc_counter is not None:
        wrapper = OxmlElement(f'w:{tc_tag}')
        cid = tc_counter[0]
        tc_counter[0] += 1
        wrapper.set(qn('w:id'), str(cid))
        wrapper.set(qn('w:author'), str(tc_attrs.get('author') or 'Reviewer'))
        if tc_attrs.get('date'):
            wrapper.set(qn('w:date'), str(tc_attrs['date']))
        wrapper.append(r_el)
        hl.append(wrapper)
    else:
        hl.append(r_el)
    paragraph._p.append(hl)


def _set_drawing_docpr_and_wrap(run, attrs: dict):
    """Apply alt/caption metadata and optional floating wrap anchor to the run's drawing XML."""
    drawing = run._r.find(_wtag('drawing'))
    if drawing is None:
        return
    alt = str(attrs.get('alt') or '').strip()
    caption = str(attrs.get('caption') or '').strip()
    wrap = str(attrs.get('wrap') or 'block').strip().lower()

    doc_pr = drawing.find(f'.//{{{WP_NS}}}docPr')
    if doc_pr is not None:
        if alt:
            doc_pr.set('descr', alt)
        if caption:
            doc_pr.set('title', f'caption:{caption}')

    raw_rot = attrs.get('rotation')
    if raw_rot:
        rot_deg = int(round(float(raw_rot))) % 360
        if rot_deg:
            xfrm = drawing.find(f'.//{{{A_NS}}}xfrm')
            if xfrm is not None:
                xfrm.set('rot', str(rot_deg * 60000))

    if wrap not in ('left', 'right'):
        return

    inline_el = drawing.find(f'{{{WP_NS}}}inline')
    if inline_el is None:
        return

    anchor = etree.Element(f'{{{WP_NS}}}anchor')
    anchor.set('distT', '0')
    anchor.set('distB', '0')
    anchor.set('distL', '114300')
    anchor.set('distR', '114300')
    anchor.set('simplePos', '0')
    anchor.set('relativeHeight', '251658240')
    anchor.set('behindDoc', '0')
    anchor.set('locked', '0')
    anchor.set('layoutInCell', '1')
    anchor.set('allowOverlap', '1')

    simple_pos = etree.SubElement(anchor, f'{{{WP_NS}}}simplePos')
    simple_pos.set('x', '0')
    simple_pos.set('y', '0')

    pos_h = etree.SubElement(anchor, f'{{{WP_NS}}}positionH')
    pos_h.set('relativeFrom', 'column')
    align_el = etree.SubElement(pos_h, f'{{{WP_NS}}}align')
    align_el.text = wrap

    pos_v = etree.SubElement(anchor, f'{{{WP_NS}}}positionV')
    pos_v.set('relativeFrom', 'paragraph')
    pos_offset = etree.SubElement(pos_v, f'{{{WP_NS}}}posOffset')
    pos_offset.text = '0'

    extent_el = inline_el.find(f'{{{WP_NS}}}extent')
    if extent_el is not None:
        anchor.append(copy.deepcopy(extent_el))

    eff_el = inline_el.find(f'{{{WP_NS}}}effectExtent')
    if eff_el is not None:
        anchor.append(copy.deepcopy(eff_el))
    else:
        eff = etree.SubElement(anchor, f'{{{WP_NS}}}effectExtent')
        eff.set('l', '0')
        eff.set('t', '0')
        eff.set('r', '0')
        eff.set('b', '0')

    wrap_sq = etree.SubElement(anchor, f'{{{WP_NS}}}wrapSquare')
    wrap_sq.set('wrapText', 'bothSides')

    if doc_pr is not None:
        anchor.append(copy.deepcopy(doc_pr))

    cnv_el = inline_el.find(f'{{{WP_NS}}}cNvGraphicFramePr')
    if cnv_el is not None:
        anchor.append(copy.deepcopy(cnv_el))
    else:
        etree.SubElement(anchor, f'{{{WP_NS}}}cNvGraphicFramePr')

    graphic_el = inline_el.find(f'{{{A_NS}}}graphic')
    if graphic_el is not None:
        anchor.append(copy.deepcopy(graphic_el))

    drawing.replace(inline_el, anchor)


def _load_docx_image_stream(raw: bytes, mime_hint: str = "") -> io.BytesIO:
    """Return a python-docx compatible image stream, converting WebP/other raster formats to PNG."""
    hint = str(mime_hint or "").lower()
    if "webp" in hint:
        from PIL import Image

        with Image.open(io.BytesIO(raw)) as im:
            out = io.BytesIO()
            im.save(out, format="PNG")
            out.seek(0)
            return out
    return io.BytesIO(raw)


def _add_image_to_paragraph(paragraph, attrs: dict, max_width_in: float):
    src = str(attrs.get('src') or '').strip()
    if not src:
        return
    width_px = attrs.get('width')
    height_px = attrs.get('height')

    add_kwargs: Dict[str, Any] = {}
    has_w = isinstance(width_px, (int, float)) and width_px > 0
    has_h = isinstance(height_px, (int, float)) and height_px > 0
    if has_w and has_h:
        w_in = max(0.2, float(width_px) / 96.0)
        h_in = max(0.2, float(height_px) / 96.0)
        scale = min(1.0, max_width_in / w_in, 9.5 / h_in)
        add_kwargs['width'] = Inches(max(0.2, w_in * scale))
        add_kwargs['height'] = Inches(max(0.2, h_in * scale))
    elif has_w:
        add_kwargs['width'] = Inches(min(max_width_in, max(0.2, float(width_px) / 96.0)))
    elif has_h:
        add_kwargs['height'] = Inches(min(9.5, max(0.2, float(height_px) / 96.0)))
    else:
        add_kwargs['width'] = Inches(min(max_width_in, 5.2))

    run = paragraph.add_run()
    if src.startswith('data:'):
        try:
            header, b64_part = src.split(',', 1)
            raw = base64.b64decode(re.sub(r'\s+', '', b64_part))
            stream = _load_docx_image_stream(raw, mime_hint=header)
            try:
                run.add_picture(stream, **add_kwargs)
            except Exception:
                from PIL import Image

                with Image.open(io.BytesIO(raw)) as im:
                    png_buf = io.BytesIO()
                    im.save(png_buf, format='PNG')
                    png_buf.seek(0)
                run.add_picture(png_buf, **add_kwargs)
            _set_drawing_docpr_and_wrap(run, attrs)
            return
        except Exception:
            pass
    elif os.path.isfile(src):
        try:
            ext = os.path.splitext(src)[1].lower()
            if ext == '.webp':
                from PIL import Image

                with Image.open(src) as im:
                    png_buf = io.BytesIO()
                    im.save(png_buf, format='PNG')
                    png_buf.seek(0)
                run.add_picture(png_buf, **add_kwargs)
            else:
                try:
                    run.add_picture(src, **add_kwargs)
                except Exception:
                    from PIL import Image

                    with Image.open(src) as im:
                        png_buf = io.BytesIO()
                        im.save(png_buf, format='PNG')
                        png_buf.seek(0)
                    run.add_picture(png_buf, **add_kwargs)
            _set_drawing_docpr_and_wrap(run, attrs)
            return
        except Exception:
            pass

    alt = str(attrs.get('alt') or ('' if src.startswith('data:') else src) or 'embedded image')
    run.add_text(f'[Image: {alt}]')


def _apply_paragraph_attrs(paragraph, attrs: Optional[dict]):
    if not attrs:
        return
    align = attrs.get('textAlign')
    if align == 'center':
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == 'right':
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif align == 'justify':
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    elif align == 'left':
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT

    lh = attrs.get('lineHeight')
    if isinstance(lh, (int, float)) and lh > 0:
        paragraph.paragraph_format.line_spacing = max(1.0, min(3.0, float(lh)))

    sb = attrs.get('spaceBefore')
    if isinstance(sb, (int, float)) and sb >= 0:
        paragraph.paragraph_format.space_before = Pt(float(sb))

    sa = attrs.get('spaceAfter')
    if isinstance(sa, (int, float)) and sa >= 0:
        paragraph.paragraph_format.space_after = Pt(float(sa))

    left_ind = attrs.get('leftIndent')
    if isinstance(left_ind, (int, float)) and not isinstance(left_ind, bool) and left_ind > 0:
        paragraph.paragraph_format.left_indent = Twips(int(round(float(left_ind) * 15.0)))

    first_ind = attrs.get('firstLineIndent')
    if isinstance(first_ind, (int, float)) and not isinstance(first_ind, bool) and first_ind != 0:
        paragraph.paragraph_format.first_line_indent = Twips(int(round(float(first_ind) * 15.0)))

    tab_stops = attrs.get('tabStops')
    if isinstance(tab_stops, list):
        for stop in tab_stops:
            pos_px = stop.get('pos') if isinstance(stop, dict) else stop
            if isinstance(pos_px, (int, float)) and not isinstance(pos_px, bool) and pos_px > 0:
                paragraph.paragraph_format.tab_stops.add_tab_stop(Twips(int(round(float(pos_px) * 15.0))))


def _close_open_comments(comment_ctx: Optional[dict], fallback_paragraph=None):
    """Close any open comment ranges on the last rendered paragraph (or fallback)."""
    if comment_ctx is None:
        return
    active = comment_ctx.get('active_comments')
    if active:
        target_p = comment_ctx.get('last_paragraph')
        if target_p is None:
            target_p = fallback_paragraph
        if target_p is not None:
            for cid in list(active):
                comments_manager.append_docx_comment_end(target_p, cid, comment_ctx)
                active.remove(cid)
    comment_ctx['last_paragraph'] = None


def _render_inline_nodes(
    paragraph,
    nodes: List[dict],
    comment_ctx: Optional[dict],
    tc_counter: List[int],
    max_width_in: float,
    defaults: Optional[Dict[str, Any]] = None,
    notes_ctx: Optional[dict] = None,
    existing_href_to_rid: Optional[Dict[str, str]] = None,
):
    def _sync_comments(target_ids: List[str]):
        if comment_ctx is None:
            return
        active_comments = comment_ctx.setdefault('active_comments', [])
        anchored = comment_ctx.setdefault('anchored', set())
        started = comment_ctx.setdefault('started', set())
        close_target = comment_ctx.get('last_paragraph') or paragraph
        for cid in list(active_comments):
            if cid not in target_ids:
                comments_manager.append_docx_comment_end(close_target, cid, comment_ctx)
                active_comments.remove(cid)
        for cid in target_ids:
            if cid not in active_comments and cid not in anchored and cid not in started:
                comments_manager.append_docx_comment_start(paragraph, cid, comment_ctx)
                active_comments.append(cid)

    for node in nodes or ():
        if not isinstance(node, dict):
            continue
        ntype = node.get('type')
        marks = node.get('marks') or []
        st = _marks_to_style_dict(marks)

        if ntype == 'text':
            txt = node.get('text') or ''
            if not txt:
                continue
            _sync_comments(st['comments'])
            if st['deletion'] is not None:
                if st['href']:
                    _append_hyperlink_run(
                        paragraph, st['href'], txt, st, defaults,
                        existing_href_to_rid=existing_href_to_rid,
                        tc_tag='del', tc_attrs=st['deletion'], tc_counter=tc_counter,
                    )
                else:
                    _append_tracked_change_run(paragraph, 'del', txt, st['deletion'], st, tc_counter, defaults)
            elif st['insertion'] is not None:
                if st['href']:
                    _append_hyperlink_run(
                        paragraph, st['href'], txt, st, defaults,
                        existing_href_to_rid=existing_href_to_rid,
                        tc_tag='ins', tc_attrs=st['insertion'], tc_counter=tc_counter,
                    )
                else:
                    _append_tracked_change_run(paragraph, 'ins', txt, st['insertion'], st, tc_counter, defaults)
            elif st['href']:
                _append_hyperlink_run(
                    paragraph, st['href'], txt, st, defaults,
                    existing_href_to_rid=existing_href_to_rid,
                )
            else:
                run = paragraph.add_run(txt)
                _apply_style_to_run(run, st, defaults=defaults)
            if comment_ctx is not None:
                comment_ctx['last_paragraph'] = paragraph
        elif ntype == 'hardBreak':
            paragraph.add_run().add_break()
        elif ntype == 'image':
            _sync_comments(st['comments'])
            _add_image_to_paragraph(paragraph, node.get('attrs') or {}, max_width_in)
            if comment_ctx is not None:
                comment_ctx['last_paragraph'] = paragraph
        elif ntype == 'mathInline':
            _sync_comments(st['comments'])
            latex = (node.get('attrs') or {}).get('latex') or ''.join(
                c.get('text', '') for c in node.get('content', [])
            )
            run = paragraph.add_run(latex)
            run.font.name = 'Cambria Math'
            run.italic = True
            if comment_ctx is not None:
                comment_ctx['last_paragraph'] = paragraph
        elif ntype == 'crossRef':
            _sync_comments(st['comments'])
            cr_attrs = node.get('attrs') or {}
            target_id = str(cr_attrs.get('targetId') or '').strip()
            display = str(cr_attrs.get('display') or cr_attrs.get('label') or target_id or 'Reference')
            safe_bm = re.sub(r'[^A-Za-z0-9_]', '_', target_id) if target_id else 'ref'
            if not safe_bm:
                safe_bm = 'ref'
            rpr = _build_ooxml_rpr(st, defaults=defaults)
            _append_ooxml_field(paragraph, f'REF {safe_bm} \\h', default_value=display, rpr=rpr)
            if comment_ctx is not None:
                comment_ctx['last_paragraph'] = paragraph
        elif ntype == 'footnote':
            _sync_comments(st['comments'])
            fn_attrs = node.get('attrs') or {}
            kind = 'endnote' if str(fn_attrs.get('kind') or 'footnote').lower() == 'endnote' else 'footnote'
            note_text = str(fn_attrs.get('text') or '')
            if notes_ctx is not None:
                if kind == 'endnote':
                    nid = notes_ctx['en_counter']
                    notes_ctx['en_counter'] += 1
                    notes_ctx['endnotes'].append((nid, note_text))
                else:
                    nid = notes_ctx['fn_counter']
                    notes_ctx['fn_counter'] += 1
                    notes_ctx['footnotes'].append((nid, note_text))
            else:
                nid = 1
            r_el = OxmlElement('w:r')
            rpr = OxmlElement('w:rPr')
            va = OxmlElement('w:vertAlign')
            va.set(qn('w:val'), 'superscript')
            rpr.append(va)
            r_el.append(rpr)
            ref_el = OxmlElement(f'w:{kind}Reference')
            ref_el.set(qn('w:id'), str(nid))
            r_el.append(ref_el)
            paragraph._p.append(r_el)
            if comment_ctx is not None:
                comment_ctx['last_paragraph'] = paragraph


def _ensure_multilevel_numbering_ids(container) -> Tuple[int, int]:
    """Ensure multi-level bullet and ordered abstractNum definitions exist in ``numbering.xml``."""
    part = getattr(container, 'part', None)
    numbering_part = getattr(part, 'numbering_part', None) if part is not None else None
    if numbering_part is None:
        return 0, 0
    numbering_el = numbering_part.numbering_definitions._numbering
    bullet_ab_id: Optional[int] = None
    ordered_ab_id: Optional[int] = None
    used_ab_ids = set()
    for ab in numbering_el.findall(_wtag('abstractNum')):
        ab_id = _safe_int(ab.get(_wtag('abstractNumId')))
        if ab_id is not None:
            used_ab_ids.add(ab_id)
        name_el = ab.find(_wtag('name'))
        nm = name_el.get(_wtag('val')) if name_el is not None else ''
        if nm == 'NP_Bullet' and ab_id is not None:
            bullet_ab_id = ab_id
        elif nm == 'NP_Ordered' and ab_id is not None:
            ordered_ab_id = ab_id

    def _next_ab_id() -> int:
        cand = 1
        while cand in used_ab_ids:
            cand += 1
        used_ab_ids.add(cand)
        return cand

    def _add_abstract(ab_id: int, name: str, ordered: bool):
        ab_el = OxmlElement('w:abstractNum')
        ab_el.set(qn('w:abstractNumId'), str(ab_id))
        mlt = OxmlElement('w:multiLevelType')
        mlt.set(qn('w:val'), 'multilevel')
        ab_el.append(mlt)
        nm_el = OxmlElement('w:name')
        nm_el.set(qn('w:val'), name)
        ab_el.append(nm_el)
        bullet_glyphs = ('•', '◦', '▪')
        ord_fmts = ('decimal', 'lowerLetter', 'lowerRoman')
        for ilvl in range(9):
            lvl = OxmlElement('w:lvl')
            lvl.set(qn('w:ilvl'), str(ilvl))
            st_el = OxmlElement('w:start')
            st_el.set(qn('w:val'), '1')
            lvl.append(st_el)
            fmt_el = OxmlElement('w:numFmt')
            fmt_el.set(qn('w:val'), ord_fmts[ilvl % 3] if ordered else 'bullet')
            lvl.append(fmt_el)
            txt_el = OxmlElement('w:lvlText')
            txt_el.set(qn('w:val'), f'%{ilvl + 1}.' if ordered else bullet_glyphs[ilvl % 3])
            lvl.append(txt_el)
            jc_el = OxmlElement('w:lvlJc')
            jc_el.set(qn('w:val'), 'left')
            lvl.append(jc_el)
            ppr = OxmlElement('w:pPr')
            ind = OxmlElement('w:ind')
            ind.set(qn('w:left'), str(720 * (ilvl + 1)))
            ind.set(qn('w:hanging'), '360')
            ppr.append(ind)
            lvl.append(ppr)
            ab_el.append(lvl)
        if hasattr(numbering_el, 'insert_element_before'):
            numbering_el.insert_element_before(ab_el, 'w:num', 'w:numIdMacAtCleanup')
        else:
            numbering_el.append(ab_el)

    if bullet_ab_id is None:
        bullet_ab_id = _next_ab_id()
        _add_abstract(bullet_ab_id, 'NP_Bullet', False)
    if ordered_ab_id is None:
        ordered_ab_id = _next_ab_id()
        _add_abstract(ordered_ab_id, 'NP_Ordered', True)
    return bullet_ab_id, ordered_ab_id


def _allocate_list_num_id(container, is_ordered: bool, ilvl: int, start_num: int) -> Optional[int]:
    part = getattr(container, 'part', None)
    numbering_part = getattr(part, 'numbering_part', None) if part is not None else None
    if numbering_part is None:
        return None
    bullet_ab_id, ordered_ab_id = _ensure_multilevel_numbering_ids(container)
    ab_id = ordered_ab_id if is_ordered else bullet_ab_id
    numbering_el = numbering_part.numbering_definitions._numbering
    num_el = numbering_el.add_num(ab_id)
    if is_ordered and start_num != 1:
        ov = OxmlElement('w:lvlOverride')
        ov.set(qn('w:ilvl'), str(ilvl))
        so = OxmlElement('w:startOverride')
        so.set(qn('w:val'), str(start_num))
        ov.append(so)
        num_el.append(ov)
    return int(num_el.numId)


def _populate_list(
    container,
    list_node: dict,
    depth: int,
    comment_ctx: Optional[dict],
    tc_counter: List[int],
    max_width_in: float,
    notes_ctx: Optional[dict] = None,
    parent_num_id: Optional[int] = None,
    parent_ltype: Optional[str] = None,
):
    ltype = list_node.get('type')
    start_num = int((list_node.get('attrs') or {}).get('start') or 1)
    ilvl = min(8, max(0, depth))
    if ltype in ('bulletList', 'orderedList'):
        if parent_num_id is not None and parent_ltype == ltype and (ltype != 'orderedList' or start_num == 1):
            cur_num_id: Optional[int] = parent_num_id
        else:
            cur_num_id = _allocate_list_num_id(container, ltype == 'orderedList', ilvl, start_num)
    else:
        cur_num_id = None

    for item in list_node.get('content') or ():
        if not isinstance(item, dict):
            continue
        checked = (item.get('attrs') or {}).get('checked', False)
        first_para = True
        for child in item.get('content') or ():
            ctype = child.get('type')
            if ctype in ('bulletList', 'orderedList', 'taskList'):
                _populate_list(
                    container, child, depth + 1, comment_ctx, tc_counter, max_width_in,
                    notes_ctx=notes_ctx, parent_num_id=cur_num_id, parent_ltype=ltype,
                )
            elif ctype == 'paragraph':
                p = container.add_paragraph()
                if first_para and cur_num_id is not None:
                    p_pr = p._p.get_or_add_pPr()
                    num_pr = p_pr.get_or_add_numPr()
                    ilvl_el = OxmlElement('w:ilvl')
                    ilvl_el.set(qn('w:val'), str(ilvl))
                    nid_el = OxmlElement('w:numId')
                    nid_el.set(qn('w:val'), str(cur_num_id))
                    num_pr.append(ilvl_el)
                    num_pr.append(nid_el)
                elif depth > 0 or ltype == 'taskList':
                    p.paragraph_format.left_indent = Inches(0.35 * (depth + 1))

                if first_para and ltype == 'taskList':
                    p.add_run('☑ ' if checked else '☐ ')

                _apply_paragraph_attrs(p, child.get('attrs'))
                _render_inline_nodes(
                    p, child.get('content') or [], comment_ctx, tc_counter, max_width_in,
                    notes_ctx=notes_ctx,
                )
                first_para = False


def _set_xml_borders(parent_pr, tag_name: str, spec: Dict[str, Tuple[str, int, str]]):
    existing = parent_pr.find(qn(f'w:{tag_name}'))
    if existing is not None:
        parent_pr.remove(existing)
    bdr_el = OxmlElement(f'w:{tag_name}')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        if edge not in spec:
            continue
        val, sz, color = spec[edge]
        edge_el = OxmlElement(f'w:{edge}')
        edge_el.set(qn('w:val'), str(val))
        if val != 'none' and sz > 0:
            edge_el.set(qn('w:sz'), str(int(sz)))
        edge_el.set(qn('w:space'), '0')
        if color:
            edge_el.set(qn('w:color'), str(color))
        bdr_el.append(edge_el)
    if hasattr(parent_pr, 'insert_element_before'):
        parent_pr.insert_element_before(
            bdr_el, 'w:shd', 'w:tblLayout', 'w:tblCellMar', 'w:tblLook',
            'w:noWrap', 'w:tcMar', 'w:textDirection', 'w:tcFitText', 'w:vAlign', 'w:hideMark',
        )
    else:
        parent_pr.append(bdr_el)


def _set_cell_shading(tc_pr, fill_hex_no_hash: str):
    existing = tc_pr.find(qn('w:shd'))
    if existing is not None:
        tc_pr.remove(existing)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill_hex_no_hash.upper())
    if hasattr(tc_pr, 'insert_element_before'):
        tc_pr.insert_element_before(
            shd, 'w:noWrap', 'w:tcMar', 'w:textDirection', 'w:tcFitText', 'w:vAlign', 'w:hideMark',
        )
    else:
        tc_pr.append(shd)


def _style_blockquote_paragraph(p):
    """Apply blockquote left-indent, spacing, and accent left border to ``p``."""
    p.paragraph_format.left_indent = Inches(0.4)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    p_pr = p._p.get_or_add_pPr()
    p_bdr = OxmlElement('w:pBdr')
    left_b = OxmlElement('w:left')
    left_b.set(qn('w:val'), 'single')
    left_b.set(qn('w:sz'), '18')
    left_b.set(qn('w:space'), '8')
    left_b.set(qn('w:color'), '2563EB')
    p_bdr.append(left_b)
    p_pr.append(p_bdr)


def _render_code_block_paragraph(p, node: dict):
    """Render a ProseMirror codeBlock node into paragraph ``p``."""
    code_text = ''.join(
        c.get('text', '') for c in (node.get('content') or []) if isinstance(c, dict)
    )
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    p_pr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), 'F4F4F4')
    p_pr.append(shd)
    run = p.add_run(code_text)
    run.font.name = 'Consolas'
    run.font.size = Pt(9)


def _render_image_block_paragraph(p, attrs: dict, max_width_in: float):
    """Render a block-level image node into paragraph ``p``."""
    align = attrs.get('align') or 'center'
    if align == 'left':
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif align == 'right':
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_image_to_paragraph(p, attrs, max_width_in)


def _render_shape_to_png_bytes(attrs: dict) -> Optional[bytes]:
    """Render a ShapeBlock AST node to a 2x supersampled RGBA PNG for crisp DOCX display."""
    try:
        from PIL import Image as _PilImage, ImageDraw as _PilImageDraw, ImageFont as _PilImageFont
    except ImportError:
        return None

    a = normalize_shape_attrs(attrs)
    scale = 2
    w_px = a['width']
    h_px = a['height']
    sw = a['strokeWidth'] * scale
    label = a['label']
    is_closed = a['shapeType'] in ('rect', 'roundRect', 'ellipse')
    extra_cap_h = 20 if (label and not is_closed) else 0

    cw = max(32, w_px * scale)
    ch = max(24, (h_px + extra_cap_h) * scale)
    img = _PilImage.new('RGBA', (cw, ch), (0, 0, 0, 0))
    draw = _PilImageDraw.Draw(img)

    def _hex_to_rgba(hex_str: str, fallback=(30, 41, 59, 255)):
        nh = _normalize_hex(hex_str)
        if not nh or len(nh) != 7:
            return fallback
        return (int(nh[1:3], 16), int(nh[3:5], 16), int(nh[5:7], 16), 255)

    stroke_rgba = (30, 41, 59, 255) if a['strokeColor'] == 'currentColor' else _hex_to_rgba(a['strokeColor'])
    fill_rgba = None if a['fillColor'] == 'none' else _hex_to_rgba(a['fillColor'])

    def _draw_styled_line(x1: float, y1: float, x2: float, y2: float) -> None:
        if a['strokeStyle'] == 'solid':
            draw.line((x1, y1, x2, y2), fill=stroke_rgba, width=sw)
            return
        if a['strokeStyle'] == 'double':
            dx, dy = x2 - x1, y2 - y1
            length = max(1.0, (dx * dx + dy * dy) ** 0.5)
            nx, ny = -dy / length, dx / length
            offset = max(3.0, sw * 0.9)
            w_sub = max(1, round(sw * 0.65))
            draw.line((x1 + nx * offset, y1 + ny * offset, x2 + nx * offset, y2 + ny * offset), fill=stroke_rgba, width=w_sub)
            draw.line((x1 - nx * offset, y1 - ny * offset, x2 - nx * offset, y2 - ny * offset), fill=stroke_rgba, width=w_sub)
            return
        dash_len = float(max(6, sw * 4) if a['strokeStyle'] == 'dashed' else max(2, sw))
        gap_len = float(max(4, sw * 2.5) if a['strokeStyle'] == 'dashed' else max(4, sw * 2.2))
        dx, dy = x2 - x1, y2 - y1
        total = max(1.0, (dx * dx + dy * dy) ** 0.5)
        ux, uy = dx / total, dy / total
        pos = 0.0
        while pos < total:
            seg_end = min(total, pos + dash_len)
            draw.line(
                (x1 + ux * pos, y1 + uy * pos, x1 + ux * seg_end, y1 + uy * seg_end),
                fill=stroke_rgba,
                width=sw,
            )
            pos = seg_end + gap_len

    box_h = h_px * scale
    if a['shapeType'] == 'hline':
        mid_y = box_h / 2.0
        _draw_styled_line(0.0, mid_y, float(cw), mid_y)
    elif a['shapeType'] == 'vline':
        mid_x = cw / 2.0
        _draw_styled_line(mid_x, 0.0, mid_x, float(box_h))
    elif a['shapeType'] == 'arrow':
        mid_y = box_h / 2.0
        head_len = min(cw * 0.35, max(16.0, sw * 4.5))
        head_half_h = min(box_h * 0.42, max(8.0, sw * 2.5))
        x_end = max(6.0, cw - head_len)
        _draw_styled_line(0.0, mid_y, x_end, mid_y)
        draw.polygon(
            [(cw - 1, mid_y), (x_end, mid_y - head_half_h), (x_end, mid_y + head_half_h)],
            fill=stroke_rgba,
        )
    else:
        pad = max(2, sw // 2 + 2)
        rect_box = [pad, pad, cw - pad - 1, box_h - pad - 1]
        bwidth = max(1, round(sw * 0.75)) if a['strokeStyle'] == 'double' else sw
        if a['shapeType'] == 'rect':
            draw.rectangle(rect_box, fill=fill_rgba, outline=stroke_rgba, width=bwidth)
            if a['strokeStyle'] == 'double' and cw > 24 and box_h > 24:
                gap = max(6, sw + 4)
                draw.rectangle([pad + gap, pad + gap, cw - pad - 1 - gap, box_h - pad - 1 - gap], outline=stroke_rgba, width=bwidth)
        elif a['shapeType'] == 'roundRect':
            radius = max(4, round(min(24, min(cw, box_h) * 0.22)))
            draw.rounded_rectangle(rect_box, radius=radius, fill=fill_rgba, outline=stroke_rgba, width=bwidth)
            if a['strokeStyle'] == 'double' and cw > 24 and box_h > 24:
                gap = max(6, sw + 4)
                draw.rounded_rectangle(
                    [pad + gap, pad + gap, cw - pad - 1 - gap, box_h - pad - 1 - gap],
                    radius=max(2, radius - gap // 2),
                    outline=stroke_rgba,
                    width=bwidth,
                )
        elif a['shapeType'] == 'ellipse':
            draw.ellipse(rect_box, fill=fill_rgba, outline=stroke_rgba, width=bwidth)
            if a['strokeStyle'] == 'double' and cw > 24 and box_h > 24:
                gap = max(6, sw + 4)
                draw.ellipse([pad + gap, pad + gap, cw - pad - 1 - gap, box_h - pad - 1 - gap], outline=stroke_rgba, width=bwidth)

    if label and not is_closed:
        try:
            font = _PilImageFont.load_default(size=18)
        except TypeError:
            font = _PilImageFont.load_default()
        tx_color = (85, 95, 110, 255)
        try:
            draw.text((cw / 2.0, box_h + (extra_cap_h * scale) / 2.0), label, fill=tx_color, font=font, anchor='mm')
        except Exception:
            draw.text((8, max(2, box_h)), label, fill=tx_color, font=font)
    elif label and is_closed:
        try:
            font = _PilImageFont.load_default(size=18)
        except TypeError:
            font = _PilImageFont.load_default()
        tx_color = (30, 41, 59, 255)
        try:
            draw.text((cw / 2.0, box_h / 2.0), label, fill=tx_color, font=font, anchor='mm')
        except Exception:
            draw.text((8, max(2, box_h // 2 - 8)), label, fill=tx_color, font=font)

    rot_deg = int(a.get('rotation') or 0) % 360
    if rot_deg:
        resample = getattr(getattr(_PilImage, 'Resampling', _PilImage), 'BICUBIC', _PilImage.BICUBIC)
        img = img.rotate(-rot_deg, expand=True, resample=resample)

    buf = io.BytesIO()
    img.save(buf, format='PNG')
    return buf.getvalue()


def _render_shape_block_paragraph(p, raw_attrs: dict, max_width_in: float):
    """Render a ShapeBlock node into paragraph ``p`` with embedded PNG and lossless metadata."""
    a = normalize_shape_attrs(raw_attrs)
    align = a['align']
    if align == 'left':
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif align == 'right':
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    png_bytes = _render_shape_to_png_bytes(a)
    if not png_bytes:
        lbl = f" [{a['label']}]" if a['label'] else ''
        p.add_run(f"[Shape: {a['shapeType']}{lbl}]")
        return

    extra_cap_h = 20 if (a['label'] and a['shapeType'] not in ('rect', 'roundRect', 'ellipse')) else 0
    base_w = float(a['width'])
    base_h = float(a['height'] + extra_cap_h)
    rot_deg = int(a.get('rotation') or 0) % 360
    if rot_deg:
        import math as _math
        rad = _math.radians(rot_deg)
        eff_w = abs(base_w * _math.cos(rad)) + abs(base_h * _math.sin(rad))
        eff_h = abs(base_w * _math.sin(rad)) + abs(base_h * _math.cos(rad))
    else:
        eff_w, eff_h = base_w, base_h
    w_in = max(0.18, eff_w / 96.0)
    h_in = max(0.15, eff_h / 96.0)
    scale = min(1.0, max_width_in / w_in, 9.5 / h_in)

    run = p.add_run()
    run.add_picture(
        io.BytesIO(png_bytes),
        width=Inches(max(0.18, w_in * scale)),
        height=Inches(max(0.15, h_in * scale)),
    )
    shape_meta_json = json.dumps(a, separators=(',', ':'), sort_keys=True)
    drawing = run._r.find(_wtag('drawing'))
    if drawing is not None:
        doc_pr = drawing.find(f'.//{{{WP_NS}}}docPr')
        if doc_pr is not None:
            doc_pr.set('title', f'shape:{shape_meta_json}')
    if a['wrap'] in ('left', 'right'):
        _set_drawing_docpr_and_wrap(run, {'wrap': a['wrap'], 'align': a['align']})


def _render_math_block_paragraph(p, node: dict):
    """Render a display mathBlock node into paragraph ``p``."""
    attrs = node.get('attrs') or {}
    latex = attrs.get('latex') or ''.join(
        c.get('text', '') for c in (node.get('content') or []) if isinstance(c, dict)
    )
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(latex)
    run.font.name = 'Cambria Math'
    run.italic = True


def _populate_table(
    container,
    table_node: dict,
    comment_ctx: Optional[dict],
    tc_counter: List[int],
    max_width_in: float,
    accent_hex: str = '#5b21b6',
    notes_ctx: Optional[dict] = None,
):
    rows_pm = [r for r in (table_node.get('content') or []) if isinstance(r, dict) and r.get('type') == 'tableRow']
    if not rows_pm:
        return

    num_rows = len(rows_pm)
    occupied: set = set()
    placements: List[Tuple[int, int, int, int, dict]] = []
    header_rows: set = set()
    max_cols = 0

    for r_idx, row_node in enumerate(rows_pm):
        col_idx = 0
        for cell_node in row_node.get('content') or ():
            if not isinstance(cell_node, dict):
                continue
            while (r_idx, col_idx) in occupied:
                col_idx += 1
            attrs = cell_node.get('attrs') or {}
            colspan = max(1, int(attrs.get('colspan') or 1))
            rowspan = max(1, int(attrs.get('rowspan') or 1))
            if cell_node.get('type') == 'tableHeader':
                header_rows.add(r_idx)
            for dr in range(rowspan):
                for dc in range(colspan):
                    if r_idx + dr < num_rows:
                        occupied.add((r_idx + dr, col_idx + dc))
            placements.append((r_idx, col_idx, colspan, min(rowspan, num_rows - r_idx), cell_node))
            col_idx += colspan
            max_cols = max(max_cols, col_idx)

    if max_cols <= 0:
        return

    avail_twips = max(480, int(round(max_width_in * _TWIPS_PER_INCH)))
    col_px: Dict[int, float] = {}
    for _, c_idx, colspan, _, cell_node in placements:
        cw = (cell_node.get('attrs') or {}).get('colwidth')
        if isinstance(cw, list):
            for k in range(colspan):
                if c_idx + k < max_cols and k < len(cw):
                    val = cw[k]
                    if isinstance(val, (int, float)) and not isinstance(val, bool) and val > 0:
                        col_px.setdefault(c_idx + k, float(val))

    has_explicit_colwidths = bool(col_px)
    default_col_tw = max(240, avail_twips // max_cols)
    col_twips: List[int] = [
        max(240, int(round(col_px[c] * 15.0))) if c in col_px else default_col_tw
        for c in range(max_cols)
    ]
    total_tw = sum(col_twips)
    if total_tw > avail_twips and total_tw > 0:
        scale = avail_twips / float(total_tw)
        col_twips = [max(240, int(round(w * scale))) for w in col_twips]

    table_style = _normalize_table_style((table_node.get('attrs') or {}).get('tableStyle'))
    tbl = container.add_table(rows=num_rows, cols=max_cols)
    base_word_style = 'Normal Table' if table_style in ('apa', 'striped') else 'Table Grid'
    try:
        tbl.style = base_word_style
    except KeyError:
        pass
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    if has_explicit_colwidths:
        tbl.autofit = False

    tbl_grid = tbl._tbl.find(_wtag('tblGrid'))
    if tbl_grid is None:
        tbl_grid = OxmlElement('w:tblGrid')
        tbl._tbl.insert(1, tbl_grid)
    else:
        for gc in list(tbl_grid.findall(_wtag('gridCol'))):
            tbl_grid.remove(gc)
    for w_tw in col_twips:
        gc = OxmlElement('w:gridCol')
        gc.set(qn('w:w'), str(w_tw))
        tbl_grid.append(gc)

    clean_accent = (_normalize_hex(accent_hex) or '#5b21b6')[1:].upper()
    light_tint = _blend_hex_with_white(clean_accent, 0.90)
    border_tint = _blend_hex_with_white(clean_accent, 0.70)

    tbl_pr = tbl._tbl.tblPr
    if table_style == 'apa':
        border_spec = {
            'top': ('single', 12, '000000'),
            'bottom': ('single', 12, '000000'),
            'left': ('none', 0, 'auto'),
            'right': ('none', 0, 'auto'),
            'insideH': ('none', 0, 'auto'),
            'insideV': ('none', 0, 'auto'),
        }
    elif table_style == 'word-grid':
        border_spec = {
            e: ('single', 4, '000000')
            for e in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')
        }
    elif table_style == 'striped':
        border_spec = {
            'top': ('single', 8, '94A3B8'),
            'bottom': ('single', 8, '94A3B8'),
            'insideH': ('single', 4, 'E2E8F0'),
            'left': ('none', 0, 'auto'),
            'right': ('none', 0, 'auto'),
            'insideV': ('none', 0, 'auto'),
        }
    elif table_style == 'accent-header':
        border_spec = {
            e: ('single', 4, border_tint)
            for e in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')
        }
    else:  # 'modern'
        border_spec = {
            e: ('single', 4, 'CBD5E1')
            for e in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')
        }
    _set_xml_borders(tbl_pr, 'tblBorders', border_spec)

    for r_idx in sorted(header_rows):
        tr_pr = tbl.rows[r_idx]._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement('w:tblHeader'))

    apa_hdr_rows = header_rows if header_rows else {0}
    body_row_ordinal: Dict[int, int] = {}
    b_ord = 0
    for r_i in range(num_rows):
        if r_i not in header_rows:
            body_row_ordinal[r_i] = b_ord
            b_ord += 1

    for r_idx, c_idx, colspan, rowspan, cell_node in placements:
        docx_cell = tbl.cell(r_idx, c_idx)
        if colspan > 1 or rowspan > 1:
            end_cell = tbl.cell(r_idx + rowspan - 1, c_idx + colspan - 1)
            docx_cell.merge(end_cell)

        attrs = cell_node.get('attrs') or {}
        bg = _normalize_hex(attrs.get('backgroundColor'))
        is_hdr = cell_node.get('type') == 'tableHeader' or r_idx in header_rows
        if header_rows:
            is_odd_body = (r_idx not in header_rows) and (body_row_ordinal.get(r_idx, 0) % 2 == 0)
        else:
            is_odd_body = (r_idx % 2 == 1)

        tc_pr = docx_cell._tc.get_or_add_tcPr()
        cell_tw = sum(col_twips[c_idx:c_idx + colspan])
        existing_tcw = tc_pr.find(_wtag('tcW'))
        if existing_tcw is not None:
            tc_pr.remove(existing_tcw)
        tc_w = OxmlElement('w:tcW')
        tc_w.set(qn('w:w'), str(cell_tw))
        tc_w.set(qn('w:type'), 'dxa')
        if hasattr(tc_pr, 'insert_element_before'):
            tc_pr.insert_element_before(
                tc_w, 'w:gridSpan', 'w:hMerge', 'w:vMerge', 'w:tcBorders',
                'w:shd', 'w:noWrap', 'w:tcMar', 'w:textDirection',
                'w:tcFitText', 'w:vAlign', 'w:hideMark',
            )
        else:
            tc_pr.append(tc_w)

        tc_bdr_spec: Dict[str, Tuple[str, int, str]] = {}
        if table_style == 'apa' and r_idx in apa_hdr_rows:
            tc_bdr_spec['bottom'] = ('single', 6, '000000')
        raw_cb = attrs.get('cellBorders')
        if isinstance(raw_cb, dict):
            for edge in ('top', 'bottom', 'left', 'right'):
                ed = raw_cb.get(edge)
                if not isinstance(ed, dict):
                    continue
                b_val = str(ed.get('val') or 'single').strip()
                b_sz = _safe_int(ed.get('sz'), 0 if b_val.lower() in ('none', 'nil') else 4) or 0
                raw_col = str(ed.get('color') or 'auto').strip()
                if raw_col.startswith('#'):
                    raw_col = raw_col[1:].upper()
                elif raw_col.lower() != 'auto':
                    raw_col = raw_col.upper()
                tc_bdr_spec[edge] = (b_val, b_sz, raw_col)
        if tc_bdr_spec:
            _set_xml_borders(tc_pr, 'tcBorders', tc_bdr_spec)

        if bg:
            _set_cell_shading(tc_pr, bg[1:].upper())
        elif table_style == 'modern' and is_hdr:
            _set_cell_shading(tc_pr, 'F1F5F9')
        elif table_style == 'striped':
            if is_hdr:
                _set_cell_shading(tc_pr, 'E2E8F0')
            elif is_odd_body:
                _set_cell_shading(tc_pr, 'F8FAFC')
        elif table_style == 'accent-header':
            if is_hdr:
                _set_cell_shading(tc_pr, clean_accent)
            elif is_odd_body:
                _set_cell_shading(tc_pr, light_tint)

        if table_style == 'accent-header' and is_hdr and (not bg or _hex_luma(bg) < 145.0):
            cell_defaults: Optional[Dict[str, Any]] = {'bold': True, 'color': '#ffffff'}
        elif is_hdr:
            cell_defaults = {'bold': True}
        else:
            cell_defaults = None

        cell_blocks = cell_node.get('content') or [{'type': 'paragraph'}]
        initial_p = docx_cell.paragraphs[0] if docx_cell.paragraphs else None
        first_p_used = False
        cell_width = cell_tw / _TWIPS_PER_INCH

        def _next_cell_paragraph():
            nonlocal first_p_used
            if not first_p_used and initial_p is not None:
                initial_p.text = ''
                first_p_used = True
                return initial_p
            first_p_used = True
            return docx_cell.add_paragraph()

        def _discard_unused_initial_p():
            nonlocal first_p_used
            if not first_p_used and initial_p is not None:
                parent_el = initial_p._element.getparent()
                if parent_el is not None:
                    parent_el.remove(initial_p._element)
                first_p_used = True

        for blk in cell_blocks:
            btype = blk.get('type')
            if btype in ('paragraph', 'heading'):
                p = _next_cell_paragraph()
                _apply_paragraph_attrs(p, blk.get('attrs'))
                _render_inline_nodes(
                    p, blk.get('content') or [], comment_ctx, tc_counter, cell_width,
                    defaults=cell_defaults, notes_ctx=notes_ctx,
                )
            elif btype == 'blockquote':
                bq_defaults: Dict[str, Any] = {'italic': True, 'color_rgb': RGBColor(0x55, 0x55, 0x55)}
                if cell_defaults and cell_defaults.get('bold'):
                    bq_defaults['bold'] = True
                for child in blk.get('content') or [{'type': 'paragraph'}]:
                    if child.get('type') == 'paragraph':
                        p = _next_cell_paragraph()
                        _style_blockquote_paragraph(p)
                        _apply_paragraph_attrs(p, child.get('attrs'))
                        _render_inline_nodes(
                            p, child.get('content') or [], comment_ctx, tc_counter, cell_width,
                            defaults=bq_defaults, notes_ctx=notes_ctx,
                        )
            elif btype == 'codeBlock':
                p = _next_cell_paragraph()
                _render_code_block_paragraph(p, blk)
            elif btype == 'mathBlock':
                p = _next_cell_paragraph()
                _render_math_block_paragraph(p, blk)
            elif btype == 'caption':
                p = _next_cell_paragraph()
                try:
                    p.style = 'Caption'
                except KeyError:
                    pass
                _render_caption_paragraph(p, blk, comment_ctx, tc_counter, cell_width, notes_ctx=notes_ctx)
            elif btype == 'image':
                p = _next_cell_paragraph()
                _render_image_block_paragraph(p, blk.get('attrs') or {}, cell_width)
            elif btype == 'shapeBlock':
                p = _next_cell_paragraph()
                _render_shape_block_paragraph(p, blk.get('attrs') or {}, cell_width)
            elif btype in ('bulletList', 'orderedList', 'taskList'):
                before_cnt = len(docx_cell.paragraphs)
                _populate_list(docx_cell, blk, 0, comment_ctx, tc_counter, cell_width, notes_ctx=notes_ctx)
                if len(docx_cell.paragraphs) > before_cnt:
                    _discard_unused_initial_p()
            elif btype == 'table':
                _close_open_comments(comment_ctx)
                _populate_table(
                    docx_cell, blk, comment_ctx, tc_counter, cell_width,
                    accent_hex=accent_hex, notes_ctx=notes_ctx,
                )
                _discard_unused_initial_p()
                # python-docx add_table() appends a mandatory trailing empty <w:p> after <w:tbl>;
                # reuse it for the next cell block so no blank paragraph is left between table and text.
                if docx_cell.paragraphs and not docx_cell.paragraphs[-1].text:
                    initial_p = docx_cell.paragraphs[-1]
                    first_p_used = False

        _close_open_comments(comment_ctx)


def _render_caption_paragraph(
    p,
    node: dict,
    comment_ctx: Optional[dict],
    tc_counter: List[int],
    max_width_in: float,
    bm_counter: Optional[List[int]] = None,
    cap_counters: Optional[Dict[str, int]] = None,
    notes_ctx: Optional[dict] = None,
):
    """Render a caption block node into a Caption-styled paragraph with bookmark and SEQ field."""
    attrs = node.get('attrs') or {}
    raw_label = str(attrs.get('label') or 'Figure').strip()
    label = raw_label.capitalize() if raw_label.lower() in ('figure', 'table', 'equation') else (raw_label or 'Figure')

    if cap_counters is None:
        cap_counters = {}
    raw_num = attrs.get('number')
    if raw_num is not None:
        try:
            number = max(1, int(raw_num))
        except (TypeError, ValueError):
            number = cap_counters.get(label, 0) + 1
    else:
        number = cap_counters.get(label, 0) + 1
    cap_counters[label] = max(cap_counters.get(label, 0), number)

    if bm_counter is not None:
        bm_id = bm_counter[0]
        bm_counter[0] += 1
    else:
        bm_id = tc_counter[0]
        tc_counter[0] += 1

    caption_id = str(attrs.get('captionId') or f'cap-{bm_id}')
    safe_bm = re.sub(r'[^A-Za-z0-9_]', '_', caption_id) or f'cap_{bm_id}'

    _apply_paragraph_attrs(p, attrs)

    bm_start = OxmlElement('w:bookmarkStart')
    bm_start.set(qn('w:id'), str(bm_id))
    bm_start.set(qn('w:name'), safe_bm)
    p._p.append(bm_start)

    p.add_run(f'{label} ')
    _append_ooxml_field(p, f'SEQ {label} \\* ARABIC', default_value=str(number))
    p.add_run(': ')
    _render_inline_nodes(p, node.get('content') or [], comment_ctx, tc_counter, max_width_in, notes_ctx=notes_ctx)

    bm_end = OxmlElement('w:bookmarkEnd')
    bm_end.set(qn('w:id'), str(bm_id))
    p._p.append(bm_end)


def _render_toc_block(doc, attrs: dict):
    """Render a ``tocBlock`` node as an OOXML Table of Contents <w:sdt> with updateFields."""
    title = str(attrs.get('title') or 'Table of Contents').strip() or 'Table of Contents'
    try:
        max_level = max(1, min(6, int(attrs.get('maxLevel') or 3)))
    except (TypeError, ValueError):
        max_level = 3
    entries = [e for e in (attrs.get('entries') or ()) if isinstance(e, dict)]

    sdt = OxmlElement('w:sdt')
    sdt_pr = OxmlElement('w:sdtPr')
    dpo = OxmlElement('w:docPartObj')
    dpg = OxmlElement('w:docPartGallery')
    dpg.set(qn('w:val'), 'Table of Contents')
    dpo.append(dpg)
    dpo.append(OxmlElement('w:docPartUnique'))
    sdt_pr.append(dpo)
    sdt.append(sdt_pr)

    sdt_content = OxmlElement('w:sdtContent')

    # Title paragraph
    tp = OxmlElement('w:p')
    tp_pr = OxmlElement('w:pPr')
    tp_style = OxmlElement('w:pStyle')
    tp_style.set(qn('w:val'), 'TOCHeading')
    tp_pr.append(tp_style)
    tp.append(tp_pr)
    tr = OxmlElement('w:r')
    tr_pr = OxmlElement('w:rPr')
    tr_pr.append(OxmlElement('w:b'))
    tr_sz = OxmlElement('w:sz')
    tr_sz.set(qn('w:val'), '28')
    tr_pr.append(tr_sz)
    tr.append(tr_pr)
    tt = OxmlElement('w:t')
    if title != title.strip():
        tt.set(qn('xml:space'), 'preserve')
    tt.text = title
    tr.append(tt)
    tp.append(tr)
    sdt_content.append(tp)

    def _append_fld_char(p_el, ftype: str):
        r = OxmlElement('w:r')
        fc = OxmlElement('w:fldChar')
        fc.set(qn('w:fldCharType'), ftype)
        r.append(fc)
        p_el.append(r)

    def _append_toc_instr(p_el):
        r = OxmlElement('w:r')
        instr = OxmlElement('w:instrText')
        instr.set(qn('xml:space'), 'preserve')
        instr.text = f' TOC \\o "1-{max_level}" \\h \\z \\u '
        r.append(instr)
        p_el.append(r)

    if entries:
        for idx, entry in enumerate(entries):
            try:
                lvl = max(1, min(6, int(entry.get('level') or 1)))
            except (TypeError, ValueError):
                lvl = 1
            etext = str(entry.get('text') or '').strip()
            ep = OxmlElement('w:p')
            ep_pr = OxmlElement('w:pPr')
            ep_style = OxmlElement('w:pStyle')
            ep_style.set(qn('w:val'), f'TOC{lvl}')
            ep_pr.append(ep_style)
            if lvl > 1:
                ind = OxmlElement('w:ind')
                ind.set(qn('w:left'), str((lvl - 1) * 240))
                ep_pr.append(ind)
            ep.append(ep_pr)
            if idx == 0:
                _append_fld_char(ep, 'begin')
                _append_toc_instr(ep)
                _append_fld_char(ep, 'separate')
            er = OxmlElement('w:r')
            et = OxmlElement('w:t')
            if etext != etext.strip():
                et.set(qn('xml:space'), 'preserve')
            et.text = etext
            er.append(et)
            ep.append(er)
            if idx == len(entries) - 1:
                _append_fld_char(ep, 'end')
            sdt_content.append(ep)
    else:
        ep = OxmlElement('w:p')
        _append_fld_char(ep, 'begin')
        _append_toc_instr(ep)
        _append_fld_char(ep, 'separate')
        _append_fld_char(ep, 'end')
        sdt_content.append(ep)

    sdt.append(sdt_content)
    body_el = doc._body._body
    sect_pr = body_el.find(_wtag('sectPr'))
    if sect_pr is not None:
        sect_pr.addprevious(sdt)
    else:
        body_el.append(sdt)

    settings_el = doc.settings.element
    uf_el = settings_el.find(_wtag('updateFields'))
    if uf_el is None:
        uf_el = OxmlElement('w:updateFields')
        uf_el.set(qn('w:val'), 'true')
        if hasattr(settings_el, 'insert_element_before'):
            settings_el.insert_element_before(
                uf_el,
                'w:hdrShapeDefaults', 'w:footnotePr', 'w:endnotePr', 'w:compat',
                'w:docVars', 'w:rsids', 'm:mathPr', 'w:attachedSchema',
                'w:themeFontLang', 'w:clrSchemeMapping', 'w:doNotIncludeSubdocsInStats',
                'w:doNotAutoCompressPictures', 'w:forceUpgrade', 'w:captions',
                'w:readModeInkLockDown', 'w:smartTagType', 'sl:schemaLibrary',
                'w:shapeDefaults', 'w:doNotEmbedSmartTags', 'w:decimalSymbol',
                'w:listSeparator',
            )
        else:
            settings_el.append(uf_el)
    else:
        uf_el.set(qn('w:val'), 'true')


def _populate_blocks(
    doc,
    blocks: List[dict],
    page_setup: dict,
    comment_ctx: Optional[dict],
    tc_counter: List[int],
    usable_width_in: float,
    accent_hex: str = '#5b21b6',
    notes_ctx: Optional[dict] = None,
):
    cur_orient = str(page_setup.get('orientation') or 'portrait').strip().lower()
    try:
        cur_cols = max(1, min(3, int(page_setup.get('columns') or 1)))
    except (TypeError, ValueError):
        cur_cols = 1
    cur_width = usable_width_in
    bm_counter = [1]
    cap_counters: Dict[str, int] = {}

    for node in blocks or ():
        if not isinstance(node, dict):
            continue
        ntype = node.get('type')
        attrs = node.get('attrs') or {}

        if ntype == 'heading':
            level = max(1, min(6, int(attrs.get('level') or 1)))
            h = doc.add_heading(level=level)
            _apply_paragraph_attrs(h, attrs)
            _render_inline_nodes(h, node.get('content') or [], comment_ctx, tc_counter, cur_width, notes_ctx=notes_ctx)

        elif ntype == 'paragraph':
            p = doc.add_paragraph()
            _apply_paragraph_attrs(p, attrs)
            _render_inline_nodes(p, node.get('content') or [], comment_ctx, tc_counter, cur_width, notes_ctx=notes_ctx)

        elif ntype == 'blockquote':
            for child in node.get('content') or [{'type': 'paragraph'}]:
                if child.get('type') == 'paragraph':
                    p = doc.add_paragraph()
                    _style_blockquote_paragraph(p)
                    _apply_paragraph_attrs(p, child.get('attrs'))
                    _render_inline_nodes(
                        p,
                        child.get('content') or [],
                        comment_ctx,
                        tc_counter,
                        cur_width,
                        defaults={'italic': True, 'color_rgb': RGBColor(0x55, 0x55, 0x55)},
                        notes_ctx=notes_ctx,
                    )

        elif ntype == 'codeBlock':
            p = doc.add_paragraph()
            _render_code_block_paragraph(p, node)

        elif ntype in ('bulletList', 'orderedList', 'taskList'):
            _populate_list(doc, node, 0, comment_ctx, tc_counter, cur_width, notes_ctx=notes_ctx)

        elif ntype == 'horizontalRule':
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(6)
            p_pr = p._p.get_or_add_pPr()
            p_bdr = OxmlElement('w:pBdr')
            bot = OxmlElement('w:bottom')
            bot.set(qn('w:val'), 'single')
            bot.set(qn('w:sz'), '6')
            bot.set(qn('w:space'), '1')
            bot.set(qn('w:color'), 'CCCCCC')
            p_bdr.append(bot)
            p_pr.append(p_bdr)

        elif ntype == 'sectionBreak':
            raw_req = attrs.get('orientation')
            req_orient = raw_req if raw_req in ('portrait', 'landscape') else cur_orient
            raw_cols = attrs.get('columns')
            try:
                req_cols = max(1, min(3, int(raw_cols))) if raw_cols is not None else cur_cols
            except (TypeError, ValueError):
                req_cols = cur_cols
            new_sec = doc.add_section(WD_SECTION.NEW_PAGE)
            cur_width = _configure_docx_section(
                new_sec,
                page_setup,
                orientation_override=req_orient,
                columns_override=req_cols,
            )
            cur_orient = req_orient
            cur_cols = req_cols

        elif ntype == 'pageBreak':
            req_orient = attrs.get('orientation')
            if req_orient in ('portrait', 'landscape') and req_orient != cur_orient:
                new_sec = doc.add_section(WD_SECTION.NEW_PAGE)
                cur_width = _configure_docx_section(
                    new_sec,
                    page_setup,
                    orientation_override=req_orient,
                    columns_override=cur_cols,
                )
                cur_orient = req_orient
            else:
                doc.add_page_break()

        elif ntype == 'caption':
            try:
                p = doc.add_paragraph(style='Caption')
            except KeyError:
                p = doc.add_paragraph()
            _render_caption_paragraph(
                p, node, comment_ctx, tc_counter, cur_width,
                bm_counter=bm_counter, cap_counters=cap_counters, notes_ctx=notes_ctx,
            )

        elif ntype == 'tocBlock':
            _close_open_comments(comment_ctx)
            _render_toc_block(doc, attrs)

        elif ntype == 'image':
            p = doc.add_paragraph()
            _render_image_block_paragraph(p, attrs, cur_width)
            cap_text = str(attrs.get('caption') or '').strip()
            if cap_text:
                cap_p = doc.add_paragraph()
                img_align = attrs.get('align') or 'center'
                if img_align == 'left':
                    cap_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                elif img_align == 'right':
                    cap_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                else:
                    cap_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cap_run = cap_p.add_run(cap_text)
                cap_run.italic = True
                cap_run.font.size = Pt(9)
                cap_run.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

        elif ntype == 'shapeBlock':
            p = doc.add_paragraph()
            _render_shape_block_paragraph(p, attrs, cur_width)

        elif ntype == 'mathBlock':
            p = doc.add_paragraph()
            _render_math_block_paragraph(p, node)

        elif ntype == 'table':
            _close_open_comments(comment_ctx)
            _populate_table(doc, node, comment_ctx, tc_counter, cur_width, accent_hex=accent_hex, notes_ctx=notes_ctx)

    _close_open_comments(comment_ctx)


def _collect_inplace_text_runs(element: etree._Element) -> Optional[List[etree._Element]]:
    """Collect ``<w:t>`` elements from direct runs and ``<w:hyperlink>`` runs if structure is plain."""
    texts: List[etree._Element] = []
    allowed_run_children = {_wtag('rPr'), _wtag('t'), _wtag('commentReference')}
    for child in element:
        tag = child.tag
        if tag in (_wtag('pPr'), _wtag('commentRangeStart'), _wtag('commentRangeEnd')):
            continue
        if tag == _wtag('r'):
            if any(sub.tag not in allowed_run_children for sub in child):
                return None
            texts.extend(child.findall(_wtag('t')))
        elif tag == _wtag('hyperlink'):
            for sub in child:
                if sub.tag != _wtag('r') or any(r_ch.tag not in allowed_run_children for r_ch in sub):
                    return None
                texts.extend(sub.findall(_wtag('t')))
        else:
            return None
    return texts


def _word_paragraph(
    element,
    previous,
    current,
    counter,
    comments,
    rels: Optional[Dict[str, Dict[str, str]]] = None,
    cid_mapping: Optional[Dict[str, str]] = None,
    review_changed: bool = False,
):
    from docx.text.paragraph import Paragraph
    if element.tag != _wtag("p") or current["type"] not in ("paragraph", "heading"):
        return False
    if previous and previous["type"] != current["type"]:
        return False
    old = (previous or {}).get("content", [])
    new = current.get("content", [])
    attrs = current.get("attrs") or {}
    prior = (previous or {}).get("attrs") or {}
    paragraph = Paragraph(element, None)
    if prior != attrs:
        changed = {k for k in prior.keys() | attrs.keys() if prior.get(k) != attrs.get(k)}
        if previous and changed - {"textAlign", "spaceBefore", "spaceAfter", "lineHeight",
                                   "leftIndent", "firstLineIndent", "tabStops"}:
            return False
        fmt = paragraph.paragraph_format
        for key, attr in (("textAlign", "alignment"), ("spaceBefore", "space_before"),
                          ("spaceAfter", "space_after"), ("lineHeight", "line_spacing"),
                          ("leftIndent", "left_indent"), ("firstLineIndent", "first_line_indent")):
            if key in changed:
                setattr(fmt, attr, None)
        if "tabStops" in changed:
            fmt.tab_stops.clear_all()
        _apply_paragraph_attrs(paragraph, {k: attrs.get(k) for k in changed})
    if old == new:
        return True

    # Keep the original runs, including invisible Word properties, wherever possible.
    texts = _collect_inplace_text_runs(element)
    if texts is not None and len(texts) == len(old) == len(new) and all(
        a["type"] == "text" and xml.text == a["text"] and b.get("text")
        and dict(a, text=b["text"]) == b for xml, a, b in zip(texts, old, new)
    ):
        for xml, b in zip(texts, new):
            xml.text = b["text"]
            xml.set(qn("xml:space"), "preserve")
        return True

    # Rebuild only plain text runs (and unchanged hyperlinks / self-contained comments).
    # Do not erase fields, drawings, bookmarks, or footnotes.
    allowed = {_wtag(k) for k in (
        "r", "rPr", "t", "delText", "ins", "del", "tab", "br",
        "hyperlink", "commentRangeStart", "commentRangeEnd", "commentReference",
    )}
    for child in element:
        if child.tag == _wtag("pPr"):
            continue
        if any(n.tag not in allowed and n.getparent().tag != _wtag("rPr")
               for n in child.iter()):
            return False

    existing_href_to_rid: Dict[str, str] = {}
    for hl_el in element.findall(".//" + _wtag("hyperlink")):
        rid = hl_el.get(f"{{{R_NS}}}id")
        if rid and rels and rid in rels:
            target = rels[rid].get("target") or ""
            if target:
                existing_href_to_rid[target] = rid

    for n in new:
        if n["type"] not in ("text", "hardBreak"):
            return False
        for m in n.get("marks", []):
            mtype = m.get("type")
            if mtype == "link":
                href = str((m.get("attrs") or {}).get("href") or "")
                if not href or (not href.startswith("#") and href not in existing_href_to_rid):
                    return False
            elif mtype == "comment" and not comments:
                return False

    if "".join(t.text or "" for t in element.iter() if t.tag in (_wtag("t"), _wtag("delText"))) != "".join(
            n.get("text", "") for n in old):
        return False

    # If the paragraph carries comment markers, verify they are self-contained and release them for re-render.
    starts_in_el: set = set()
    ends_in_el: set = set()
    refs_in_el: set = set()
    has_cmt_markers = any(
        element.find(".//" + _wtag(t)) is not None
        for t in ("commentRangeStart", "commentRangeEnd", "commentReference")
    )
    if has_cmt_markers:
        if not comments:
            return False
        if review_changed:
            rev_map = {cid: tid for tid, cids in comments.get("id_map", {}).items() for cid in cids}
        else:
            rev_map = cid_mapping or {}
        for tag_name, bucket in (
            ("commentRangeStart", starts_in_el),
            ("commentRangeEnd", ends_in_el),
            ("commentReference", refs_in_el),
        ):
            for marker in element.findall(".//" + _wtag(tag_name)):
                tid = rev_map.get(marker.get(_wtag("id")) or "")
                if not tid:
                    return False
                bucket.add(tid)
        if not starts_in_el or starts_in_el != ends_in_el or starts_in_el != refs_in_el:
            return False
        for tid in starts_in_el:
            comments.get("anchored", set()).discard(tid)
            comments.get("started", set()).discard(tid)

    paragraph.clear()
    _render_inline_nodes(
        paragraph, new, comments, counter, 6.5,
        existing_href_to_rid=existing_href_to_rid,
    )
    _close_open_comments(comments, paragraph)
    return True


def _patch_word_block(
    element,
    old,
    new,
    counter,
    comments,
    rels: Optional[Dict[str, Dict[str, str]]] = None,
    cid_mapping: Optional[Dict[str, str]] = None,
    review_changed: bool = False,
):
    if old == new:
        return True
    if element.tag == _wtag("p"):
        return _word_paragraph(
            element, old, new, counter, comments,
            rels=rels, cid_mapping=cid_mapping, review_changed=review_changed,
        )
    children = {"table": ("tbl", "tr"), "tableRow": ("tr", "tc"),
                "tableCell": ("tc", "p"), "tableHeader": ("tc", "p")}
    if old["type"] not in children or dict(old, content=new.get("content")) != new:
        return False
    parent, child = children[old["type"]]
    nodes = element.findall(_wtag(child))
    left, right = old.get("content", []), new.get("content", [])
    return (element.tag == _wtag(parent) and len(nodes) == len(left) == len(right)
            and all(_patch_word_block(
                el, a, b, counter, comments,
                rels=rels, cid_mapping=cid_mapping, review_changed=review_changed,
            ) for el, a, b in zip(nodes, left, right)))


def _build_hf_part_bytes(
    tag_name: str,
    text: str,
    include_page_nums: bool = False,
    existing_bytes: Optional[bytes] = None,
) -> bytes:
    """Build or update a ``word/headerN.xml`` or ``word/footerN.xml`` XML payload."""
    from docx.oxml import parse_xml
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    if existing_bytes:
        try:
            hf_root = etree.fromstring(existing_bytes, parser)
            for p_el in list(hf_root.findall(_wtag('p'))):
                hf_root.remove(p_el)
        except Exception:
            hf_root = parse_xml(f'<w:{tag_name} {nsdecls("w", "r")}/>')
    else:
        hf_root = parse_xml(f'<w:{tag_name} {nsdecls("w", "r")}/>')

    p_el = OxmlElement('w:p')
    p_pr = OxmlElement('w:pPr')
    p_style = OxmlElement('w:pStyle')
    p_style.set(qn('w:val'), 'Header' if tag_name == 'hdr' else 'Footer')
    p_pr.append(p_style)
    if text or include_page_nums:
        jc = OxmlElement('w:jc')
        jc.set(qn('w:val'), 'left')
        p_pr.append(jc)
    p_el.append(p_pr)

    if text:
        r_el = OxmlElement('w:r')
        t_el = OxmlElement('w:t')
        if text != text.strip():
            t_el.set(qn('xml:space'), 'preserve')
        t_el.text = text
        r_el.append(t_el)
        p_el.append(r_el)

    if include_page_nums:
        r_tab = OxmlElement('w:r')
        tab = OxmlElement('w:ptab')
        tab.set(qn('w:alignment'), 'right')
        tab.set(qn('w:relativeTo'), 'margin')
        tab.set(qn('w:leader'), 'none')
        r_tab.append(tab)
        p_el.append(r_tab)

        def _add_plain(txt: str):
            r = OxmlElement('w:r')
            t = OxmlElement('w:t')
            if txt != txt.strip():
                t.set(qn('xml:space'), 'preserve')
            t.text = txt
            r.append(t)
            p_el.append(r)

        def _add_fld(fname: str):
            for ftype in ('begin', 'separate', 'end'):
                if ftype == 'separate':
                    ri = OxmlElement('w:r')
                    ins = OxmlElement('w:instrText')
                    ins.set(qn('xml:space'), 'preserve')
                    ins.text = f' {fname} '
                    ri.append(ins)
                    p_el.append(ri)
                rf = OxmlElement('w:r')
                fc = OxmlElement('w:fldChar')
                fc.set(qn('w:fldCharType'), ftype)
                rf.append(fc)
                p_el.append(rf)
                if ftype == 'separate':
                    _add_plain('1')

        _add_plain(' Page ')
        _add_fld('PAGE')
        _add_plain(' of ')
        _add_fld('NUMPAGES')

    hf_root.append(p_el)
    return etree.tostring(hf_root, encoding='UTF-8', xml_declaration=True, standalone=True)


def _apply_in_place_page_setup_to_zip(
    body: etree._Element,
    before_setup: dict,
    after_setup: dict,
    original: zipfile.ZipFile,
    names: set,
    parser: etree.XMLParser,
    part_overrides: Dict[str, bytes],
) -> bool:
    """Update trailing ``body/w:sectPr`` and header/footer XML parts in-place when structure matches."""
    sect_pr = body.find(_wtag('sectPr'))
    if sect_pr is None:
        return False

    all_sect_prs = _collect_body_sect_prs(body)
    geom_keys = (
        'page_size', 'orientation', 'margin',
        'margin_left_in', 'margin_right_in', 'margin_top_in', 'margin_bottom_in',
        'columns',
    )
    if len(all_sect_prs) > 1 and any(before_setup.get(k) != after_setup.get(k) for k in geom_keys):
        return False

    merged_setup = copy.deepcopy(DEFAULT_PAGE_SETUP)
    for k, v in (after_setup or {}).items():
        if v is not None:
            merged_setup[k] = v

    _apply_page_setup_to_sectpr(sect_pr, merged_setup, apply_title_pg=True)

    header_text = str(merged_setup.get('header_text') or '').strip()
    footer_text = str(merged_setup.get('footer_text') or '').strip()
    show_page_nums = bool(merged_setup.get('show_page_numbers', True))
    diff_first = bool(merged_setup.get('different_first_page', False))
    fp_header = str(merged_setup.get('first_page_header') or '').strip()
    fp_footer = str(merged_setup.get('first_page_footer') or '').strip()

    hf_keys = (
        'header_text', 'footer_text', 'show_page_numbers',
        'different_first_page', 'first_page_header', 'first_page_footer',
    )
    if not any(before_setup.get(k) != after_setup.get(k) for k in hf_keys):
        return True

    ct_ns = 'http://schemas.openxmlformats.org/package/2006/content-types'
    header_rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header'
    footer_rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer'
    header_ct = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml'
    footer_ct = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml'

    rels_path = 'word/_rels/document.xml.rels'
    if rels_path in names:
        rels_root = etree.fromstring(original.read(rels_path), parser)
    else:
        rels_root = etree.Element('Relationships', nsmap={None: REL_NS})

    ct_root = etree.fromstring(original.read('[Content_Types].xml'), parser)
    rels_modified = False

    existing_rids = {el.get('Id') for el in rels_root.findall(f'{{{REL_NS}}}Relationship') if el.get('Id')}
    rid_to_target = {
        el.get('Id'): (el.get('Target') or '')
        for el in rels_root.findall(f'{{{REL_NS}}}Relationship')
        if el.get('Id')
    }

    def _next_rid() -> str:
        n = 1
        while f'rId{n}' in existing_rids:
            n += 1
        rid = f'rId{n}'
        existing_rids.add(rid)
        return rid

    def _find_ref_target(ref_local: str, ref_type: str) -> Optional[str]:
        for ref in sect_pr.findall(_wtag(ref_local)):
            rt = (ref.get(_wtag('type')) or 'default').strip().lower()
            if rt != ref_type:
                continue
            rid = ref.get(f'{{{R_NS}}}id')
            if rid and rid in rid_to_target:
                tgt = rid_to_target[rid].lstrip('/')
                if not tgt.startswith('word/'):
                    tgt = posixpath.normpath(posixpath.join('word', tgt))
                if tgt in names or tgt in part_overrides:
                    return tgt
        return None

    def _create_hf_part(is_header: bool, ref_type: str) -> str:
        nonlocal rels_modified
        prefix = 'header' if is_header else 'footer'
        n = 1
        while f'word/{prefix}{n}.xml' in names or f'word/{prefix}{n}.xml' in part_overrides:
            n += 1
        part_name = f'word/{prefix}{n}.xml'
        rid = _next_rid()
        rel_el = etree.SubElement(rels_root, f'{{{REL_NS}}}Relationship')
        rel_el.set('Id', rid)
        rel_el.set('Type', header_rel if is_header else footer_rel)
        rel_el.set('Target', f'{prefix}{n}.xml')
        rid_to_target[rid] = f'{prefix}{n}.xml'

        ov_part = f'/{part_name}'
        if not any(el.get('PartName') == ov_part for el in ct_root.findall(f'{{{ct_ns}}}Override')):
            ov_el = etree.SubElement(ct_root, f'{{{ct_ns}}}Override')
            ov_el.set('PartName', ov_part)
            ov_el.set('ContentType', header_ct if is_header else footer_ct)

        ref_tag = 'w:headerReference' if is_header else 'w:footerReference'
        ref_el = OxmlElement(ref_tag)
        ref_el.set(qn('w:type'), ref_type)
        ref_el.set(qn('r:id'), rid)
        if hasattr(sect_pr, 'insert_element_before'):
            sect_pr.insert_element_before(
                ref_el,
                'w:footnotePr', 'w:endnotePr', 'w:type', 'w:pgSz', 'w:pgMar',
                'w:paperSrc', 'w:pgBorders', 'w:lnNumType', 'w:pgNumType', 'w:cols',
                'w:formProt', 'w:vAlign', 'w:noEndnote', 'w:titlePg',
                'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid',
                'w:printerSettings', 'w:sectPrChange',
            )
        else:
            sect_pr.insert(0, ref_el)
        rels_modified = True
        return part_name

    def _sync_hf(is_header: bool, ref_type: str, text: str, include_pg: bool):
        ref_local = 'headerReference' if is_header else 'footerReference'
        xml_tag = 'hdr' if is_header else 'ftr'
        target_part = _find_ref_target(ref_local, ref_type)
        if text or include_pg:
            if target_part is None:
                target_part = _create_hf_part(is_header, ref_type)
                existing_bytes = None
            else:
                existing_bytes = part_overrides.get(target_part) or (original.read(target_part) if target_part in names else None)
            part_overrides[target_part] = _build_hf_part_bytes(
                xml_tag, text, include_page_nums=include_pg, existing_bytes=existing_bytes,
            )
        elif target_part is not None:
            existing_bytes = part_overrides.get(target_part) or (original.read(target_part) if target_part in names else None)
            part_overrides[target_part] = _build_hf_part_bytes(
                xml_tag, '', include_page_nums=False, existing_bytes=existing_bytes,
            )

    if before_setup.get('header_text') != after_setup.get('header_text'):
        _sync_hf(True, 'default', header_text, False)
    if (before_setup.get('footer_text') != after_setup.get('footer_text')
            or before_setup.get('show_page_numbers') != after_setup.get('show_page_numbers')):
        _sync_hf(False, 'default', footer_text, show_page_nums)
    if diff_first and (before_setup.get('first_page_header') != after_setup.get('first_page_header')
                       or before_setup.get('different_first_page') != after_setup.get('different_first_page')):
        _sync_hf(True, 'first', fp_header, False)
    if diff_first and (before_setup.get('first_page_footer') != after_setup.get('first_page_footer')
                       or before_setup.get('different_first_page') != after_setup.get('different_first_page')):
        _sync_hf(False, 'first', fp_footer, False)

    if rels_modified:
        part_overrides[rels_path] = etree.tostring(rels_root, encoding='UTF-8', xml_declaration=True, standalone=True)
        part_overrides['[Content_Types].xml'] = etree.tostring(ct_root, encoding='UTF-8', xml_declaration=True, standalone=True)

    return True


def _strip_comments_metadata_in_overrides(
    original: zipfile.ZipFile,
    names: set,
    parser: etree.XMLParser,
    part_overrides: Dict[str, bytes],
):
    """Remove comments/commentsExtended overrides and relationships when all comments are deleted."""
    ct_ns = 'http://schemas.openxmlformats.org/package/2006/content-types'
    ct_bytes = part_overrides.get('[Content_Types].xml') or original.read('[Content_Types].xml')
    ct_root = etree.fromstring(ct_bytes, parser)
    ct_changed = False
    for ov in list(ct_root.findall(f'{{{ct_ns}}}Override')):
        if ov.get('PartName') in ('/word/comments.xml', '/word/commentsExtended.xml'):
            ct_root.remove(ov)
            ct_changed = True
    if ct_changed:
        part_overrides['[Content_Types].xml'] = etree.tostring(
            ct_root, encoding='UTF-8', xml_declaration=True, standalone=True,
        )

    rels_path = 'word/_rels/document.xml.rels'
    if rels_path in names or rels_path in part_overrides:
        rels_bytes = part_overrides.get(rels_path) or original.read(rels_path)
        rels_root = etree.fromstring(rels_bytes, parser)
        rels_changed = False
        for rel in list(rels_root.findall(f'{{{REL_NS}}}Relationship')):
            tgt = (rel.get('Target') or '').lstrip('/').lower()
            rtype = (rel.get('Type') or '').lower()
            if tgt in ('comments.xml', 'commentsextended.xml', 'word/comments.xml', 'word/commentsextended.xml') or (
                'comments' in rtype
            ):
                rels_root.remove(rel)
                rels_changed = True
        if rels_changed:
            part_overrides[rels_path] = etree.tostring(
                rels_root, encoding='UTF-8', xml_declaration=True, standalone=True,
            )


def _update_core_xml_author(core_bytes: bytes, doc_author: str, parser) -> Optional[bytes]:
    """Update ``cp:lastModifiedBy`` (and missing/generic ``dc:creator``) in ``docProps/core.xml``."""
    if not doc_author:
        return None
    core_root = etree.fromstring(core_bytes, parser)
    lmb_el = core_root.find(f"{{{CP_NS}}}lastModifiedBy")
    cur_lmb = (lmb_el.text or "").strip() if lmb_el is not None else ""
    cr_el = core_root.find(f"{{{DC_NS}}}creator")
    cur_cr = (cr_el.text or "").strip() if cr_el is not None else ""
    changed = False
    if lmb_el is None:
        lmb_el = etree.SubElement(core_root, f"{{{CP_NS}}}lastModifiedBy")
        lmb_el.text = doc_author
        changed = True
    elif cur_lmb != doc_author:
        lmb_el.text = doc_author
        changed = True
    if cr_el is None:
        cr_el = etree.SubElement(core_root, f"{{{DC_NS}}}creator")
        cr_el.text = doc_author
        changed = True
    elif cur_cr.lower() in ("", "python-docx", "user") and cur_cr != doc_author:
        cr_el.text = doc_author
        changed = True
    if not changed:
        return None
    return etree.tostring(core_root, encoding="UTF-8", xml_declaration=True, standalone=True)


def preserve_docx_text(source, before, after, output_path):
    """Edit mapped blocks inside the original package and decline ambiguous conversions."""
    import shutil
    from docx.oxml import parse_xml
    if not source or not before or not str(source).lower().endswith(".docx"):
        return False
    before_setup = before.get("page_setup") or {}
    after_setup = after.get("page_setup") or {}
    page_setup_changed = before_setup != after_setup
    old = before["doc"].get("content", [])
    new = after["doc"].get("content", [])
    review_changed = before.get("comments", []) != after.get("comments", [])
    doc_author = str((after or {}).get("doc_author") or "").strip()
    parser = etree.XMLParser(resolve_entities=False, no_network=True)

    core_override: Optional[bytes] = None
    if old == new and not review_changed and not page_setup_changed:
        if doc_author:
            try:
                with zipfile.ZipFile(source) as zchk:
                    if "docProps/core.xml" in zchk.namelist():
                        core_override = _update_core_xml_author(
                            zchk.read("docProps/core.xml"), doc_author, parser
                        )
            except Exception:
                core_override = None
        if core_override is None:
            shutil.copyfile(source, output_path)
            return True

    with zipfile.ZipFile(source) as original:
        names = set(original.namelist())
        if any(n.startswith("_xmlsignatures/") for n in names):
            return False
        root = parse_xml(original.read("word/document.xml"))
        body = root.find(_wtag("body"))
        blocks = [el for el in body if el.tag != _wtag("sectPr")]
        if len(blocks) != len(old) and old != new:
            return False

        part_overrides: Dict[str, bytes] = {}
        if core_override is not None:
            part_overrides["docProps/core.xml"] = core_override
        elif doc_author and "docProps/core.xml" in names:
            updated_core = _update_core_xml_author(
                original.read("docProps/core.xml"), doc_author, parser
            )
            if updated_core is not None:
                part_overrides["docProps/core.xml"] = updated_core
        if page_setup_changed:
            if not _apply_in_place_page_setup_to_zip(
                body, before_setup, after_setup, original, names, parser, part_overrides,
            ):
                return False

        counter = [1 + max((int(el.get(_wtag("id"))) for el in root.iter()
                            if el.get(_wtag("id"), "").isdigit()), default=0)]
        rels = _parse_rels(original, names, parser)
        mapping: Dict[str, str] = {}
        if review_changed or after.get("comments") or before.get("comments"):
            mapping = _build_cid_to_thread_id(original, names, parser, root)

        comments = None
        initially_anchored: set = set()
        if review_changed:
            comments = comments_manager.prepare_docx_comment_context(after.get("comments", []))
            seen = set()
            for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"):
                for marker in list(root.iter(_wtag(tag))):
                    thread = mapping.get(marker.get(_wtag("id")))
                    ids = comments["id_map"].get(thread) if thread else None
                    parent = marker.getparent()
                    if not ids:
                        parent.remove(marker)
                        if (tag == "commentReference" and parent.tag == _wtag("r")
                                and all(ch.tag == _wtag("rPr") for ch in parent)):
                            gp = parent.getparent()
                            if gp is not None:
                                gp.remove(parent)
                        continue
                    if (tag, thread) not in seen:
                        seen.add((tag, thread))
                        for cid in ids:
                            clone = copy.deepcopy(marker)
                            clone.set(_wtag("id"), cid)
                            marker.addprevious(clone)
                        if tag == "commentReference":
                            comments["anchored"].add(thread)
                    parent.remove(marker)
        elif after.get("comments"):
            id_map: Dict[str, List[str]] = {}
            for cid, tid in mapping.items():
                id_map.setdefault(tid, []).append(cid)
            anchored: set = set()
            for ref in root.iter(_wtag("commentReference")):
                tid = mapping.get(ref.get(_wtag("id")) or "")
                if tid:
                    anchored.add(tid)
            initially_anchored = set(anchored)
            comments = {
                "id_map": id_map,
                "records": [],
                "started": set(),
                "anchored": anchored,
            }

        if old != new:
            # Match the common ends before considering a contiguous insertion or removal.
            start = 0
            while start < min(len(old), len(new)) and old[start] == new[start]:
                start += 1
            end = 0
            while end < min(len(old), len(new)) - start and old[-1-end] == new[-1-end]:
                end += 1
            left, right = old[start:len(old)-end], new[start:len(new)-end]
            if len(left) == len(right):
                for el, a, b in zip(blocks[start:], left, right):
                    if not _patch_word_block(
                        el, a, b, counter, comments,
                        rels=rels, cid_mapping=mapping, review_changed=review_changed,
                    ):
                        return False
            elif not left:
                for offset, node in enumerate(right):
                    el = OxmlElement("w:p")
                    if node["type"] != "paragraph" or not _word_paragraph(
                        el, None, node, counter, comments,
                        rels=rels, cid_mapping=mapping, review_changed=review_changed,
                    ):
                        return False
                    body.insert(start + offset, el)
            elif not right:
                for el, node in zip(blocks[start:], left):
                    if (node["type"] != "paragraph" or el.tag != _wtag("p")
                        or el.find(".//" + _wtag("sectPr")) is not None
                        or any(child.tag not in (_wtag("r"), _wtag("pPr")) for child in el)
                        or any(child.tag not in (_wtag("t"), _wtag("rPr"))
                               for run in el.findall(_wtag("r")) for child in run)):
                        return False
                    body.remove(el)
            else:
                return False

        if review_changed and comments and set(comments["id_map"]) != comments["anchored"]:
            return False
        if not review_changed and comments and initially_anchored != comments["anchored"]:
            return False

        skip_parts: set = set()
        if review_changed and comments is not None and not comments["records"]:
            skip_parts.update(("word/comments.xml", "word/commentsExtended.xml"))
            _strip_comments_metadata_in_overrides(original, names, parser, part_overrides)

        data = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
        with zipfile.ZipFile(output_path, "w") as target:
            for info in original.infolist():
                if info.filename in skip_parts:
                    continue
                if info.filename == "word/document.xml":
                    payload_bytes = data
                elif info.filename in part_overrides:
                    payload_bytes = part_overrides[info.filename]
                else:
                    payload_bytes = original.read(info)
                target.writestr(copy.copy(info), payload_bytes)
            for fname, payload_bytes in part_overrides.items():
                if fname not in names and fname not in skip_parts:
                    target.writestr(fname, payload_bytes)
    if review_changed and comments and comments["records"]:
        comments_manager.inject_docx_comments_parts(output_path, comments["records"])
    return True


def _build_notes_xml_bytes(root_tag: str, item_tag: str, ref_tag: str, entries: List[Tuple[int, str]]) -> bytes:
    """Build valid OOXML ``word/footnotes.xml`` or ``word/endnotes.xml`` bytes."""
    root = etree.Element(_wtag(root_tag), nsmap={'w': W_NS})

    def _add_special(ntype: str, nid: str, marker_tag: str):
        el = etree.SubElement(root, _wtag(item_tag))
        el.set(_wtag('type'), ntype)
        el.set(_wtag('id'), nid)
        p = etree.SubElement(el, _wtag('p'))
        r = etree.SubElement(p, _wtag('r'))
        etree.SubElement(r, _wtag(marker_tag))

    _add_special('separator', '-1', 'separator')
    _add_special('continuationSeparator', '0', 'continuationSeparator')

    for nid, text in entries:
        el = etree.SubElement(root, _wtag(item_tag))
        el.set(_wtag('id'), str(nid))
        lines = (text or '').split('\n') or ['']
        for idx, line in enumerate(lines):
            p = etree.SubElement(el, _wtag('p'))
            if idx == 0:
                r_ref = etree.SubElement(p, _wtag('r'))
                rpr = etree.SubElement(r_ref, _wtag('rPr'))
                va = etree.SubElement(rpr, _wtag('vertAlign'))
                va.set(_wtag('val'), 'superscript')
                etree.SubElement(r_ref, _wtag(ref_tag))
                r_sp = etree.SubElement(p, _wtag('r'))
                t_sp = etree.SubElement(r_sp, _wtag('t'))
                t_sp.set(f'{{{XML_NS}}}space', 'preserve')
                t_sp.text = ' '
            r_txt = etree.SubElement(p, _wtag('r'))
            t_txt = etree.SubElement(r_txt, _wtag('t'))
            if line != line.strip():
                t_txt.set(f'{{{XML_NS}}}space', 'preserve')
            t_txt.text = line

    return etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def _inject_docx_notes_parts(
    docx_path: str,
    footnotes: List[Tuple[int, str]],
    endnotes: List[Tuple[int, str]],
):
    """Inject ``word/footnotes.xml`` and/or ``word/endnotes.xml`` into an existing ``.docx``."""
    import shutil
    if not footnotes and not endnotes:
        return

    ct_ns = 'http://schemas.openxmlformats.org/package/2006/content-types'
    fn_rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes'
    en_rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes'
    fn_ct = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml'
    en_ct = 'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml'

    new_parts: Dict[str, bytes] = {}
    ct_entries: List[Tuple[str, str]] = []
    rel_entries: List[Tuple[str, str]] = []
    if footnotes:
        new_parts['word/footnotes.xml'] = _build_notes_xml_bytes('footnotes', 'footnote', 'footnoteRef', footnotes)
        ct_entries.append(('/word/footnotes.xml', fn_ct))
        rel_entries.append((fn_rel, 'footnotes.xml'))
    if endnotes:
        new_parts['word/endnotes.xml'] = _build_notes_xml_bytes('endnotes', 'endnote', 'endnoteRef', endnotes)
        ct_entries.append(('/word/endnotes.xml', en_ct))
        rel_entries.append((en_rel, 'endnotes.xml'))

    abs_path = os.path.abspath(docx_path)
    out_dir = os.path.dirname(abs_path) or '.'
    fd, tmp_path = tempfile.mkstemp(prefix='docx_notes_', suffix='.docx', dir=out_dir)
    os.close(fd)

    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    skip_parts = set(new_parts.keys()) | {'[Content_Types].xml', 'word/_rels/document.xml.rels'}
    try:
        with zipfile.ZipFile(abs_path, 'r') as zin, zipfile.ZipFile(
            tmp_path, 'w', compression=zipfile.ZIP_DEFLATED
        ) as zout:
            names = set(zin.namelist())
            for info in zin.infolist():
                if info.filename in skip_parts:
                    continue
                zout.writestr(info, zin.read(info.filename))

            ct_root = etree.fromstring(zin.read('[Content_Types].xml'), parser)
            overrides = {
                el.get('PartName'): el
                for el in ct_root.findall(f'{{{ct_ns}}}Override')
                if el.get('PartName')
            }
            for part_name, ctype in ct_entries:
                el = overrides.get(part_name)
                if el is None:
                    el = etree.SubElement(ct_root, f'{{{ct_ns}}}Override')
                    el.set('PartName', part_name)
                el.set('ContentType', ctype)
            zout.writestr(
                '[Content_Types].xml',
                etree.tostring(ct_root, xml_declaration=True, encoding='UTF-8', standalone=True),
            )

            rels_path = 'word/_rels/document.xml.rels'
            if rels_path in names:
                rels_root = etree.fromstring(zin.read(rels_path), parser)
            else:
                rels_root = etree.Element('Relationships', nsmap={None: REL_NS})
            existing_ids = {el.get('Id') for el in rels_root.findall(f'{{{REL_NS}}}Relationship') if el.get('Id')}
            by_type = {el.get('Type'): el for el in rels_root.findall(f'{{{REL_NS}}}Relationship') if el.get('Type')}

            def _next_rid() -> str:
                n = 1
                while f'rId{n}' in existing_ids:
                    n += 1
                rid = f'rId{n}'
                existing_ids.add(rid)
                return rid

            for rtype, tgt in rel_entries:
                if rtype not in by_type:
                    el = etree.SubElement(rels_root, f'{{{REL_NS}}}Relationship')
                    el.set('Id', _next_rid())
                    el.set('Type', rtype)
                    el.set('Target', tgt)
            zout.writestr(
                rels_path,
                etree.tostring(rels_root, xml_declaration=True, encoding='UTF-8', standalone=True),
            )
            for pname, pbytes in new_parts.items():
                zout.writestr(pname, pbytes)

        os.replace(tmp_path, abs_path)
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
        raise


def prosemirror_to_docx(payload: dict, output_path: str) -> bool:
    """Serialize a ProseMirror document payload {'doc', 'comments', 'page_setup'} to a .docx file."""
    if not DOCX_AVAILABLE:
        raise RuntimeError("python-docx is required for DOCX export.")

    if isinstance(payload, dict) and 'doc' in payload:
        doc_node = payload.get('doc') or {}
        comments = payload.get('comments') or []
        raw_setup = payload.get('page_setup') or {}
    else:
        doc_node = payload or {}
        comments = []
        raw_setup = {}

    page_setup = copy.deepcopy(DEFAULT_PAGE_SETUP)
    if isinstance(raw_setup, dict):
        for k, v in raw_setup.items():
            if v is not None:
                page_setup[k] = v

    doc = DocxDocument()
    doc_author = str(payload.get("doc_author") or "").strip() if isinstance(payload, dict) else ""
    if doc_author:
        doc.core_properties.author = doc_author
        doc.core_properties.last_modified_by = doc_author
    usable_width_in = _configure_docx_section(doc.sections[0], page_setup, apply_title_pg=True)
    _apply_header_footer(doc.sections[0], page_setup)

    family = str(payload.get("visual_font") or "Calibri")
    size = float(payload.get("visual_font_size") or 11)
    normal_style = doc.styles["Normal"]
    normal_style.font.name = family
    normal_style.font.size = Pt(size)
    # Calibri single spacing includes font leading. Match the editor's 1.5 em baseline.
    normal_style.paragraph_format.line_spacing = 1.23
    normal_style.paragraph_format.space_before = Pt(0)
    normal_style.paragraph_format.space_after = Pt(8)
    for level, points in enumerate((20, 15.5, 13, 11.5, 11, 11), 1):
        style = doc.styles[f"Heading {level}"]
        style.font.name = family
        fonts = style.element.rPr.rFonts
        for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            fonts.attrib.pop(qn("w:" + attr), None)
        style.font.size = Pt(points)
        style.font.bold = True
        style.font.italic = False
        style.font.color.rgb = RGBColor.from_string("000000")
        style.paragraph_format.line_spacing = 1.04
        style.paragraph_format.space_before = Pt(14)
        style.paragraph_format.space_after = Pt(6)
    for name in ("Header", "Footer"):
        style = doc.styles[name]
        style.font.name = "Calibri"
        style.font.size = Pt(9.5)
        style.font.color.rgb = RGBColor.from_string("475569")
        style.paragraph_format.space_after = Pt(0)
        style.paragraph_format.line_spacing = 1.0

    comment_ctx = comments_manager.prepare_docx_comment_context(comments) if comments else None
    tc_counter = [1]
    notes_ctx = {'footnotes': [], 'endnotes': [], 'fn_counter': 1, 'en_counter': 1}

    accent_hex = _normalize_hex(
        page_setup.get('accent_color')
        or (payload.get('theme_accent') if isinstance(payload, dict) else None)
    ) or '#5b21b6'

    blocks = doc_node.get('content') if isinstance(doc_node, dict) else []
    _populate_blocks(
        doc, blocks or [], page_setup, comment_ctx, tc_counter, usable_width_in,
        accent_hex=accent_hex, notes_ctx=notes_ctx,
    )

    if comment_ctx is not None:
        comments_manager.attach_unanchored_docx_comments(doc, comment_ctx)

    doc.save(output_path)

    if comment_ctx is not None and comment_ctx.get('records'):
        comments_manager.inject_docx_comments_parts(output_path, comment_ctx['records'])
    if notes_ctx['footnotes'] or notes_ctx['endnotes']:
        _inject_docx_notes_parts(output_path, notes_ctx['footnotes'], notes_ctx['endnotes'])

    return True
