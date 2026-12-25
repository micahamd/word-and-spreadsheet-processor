"""Headless Markdown <-> ProseMirror JSON AST converter and universal document importer."""

import base64
import copy
import json
import os
import re
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import unquote

import comments_manager
from core.docx_ast import (
    DEFAULT_PAGE_SETUP,
    MARGIN_INCHES,
    PAGE_DIMENSIONS,
    VALID_TABLE_STYLES,
    _normalize_table_style,
    docx_to_prosemirror,
    normalize_shape_attrs,
)



try:
    from text_cleaner import clean_document
    TEXT_CLEANER_AVAILABLE = True
except ImportError:
    clean_document = None  # type: ignore
    TEXT_CLEANER_AVAILABLE = False


# ---------------------------------------------------------------------------
# Constants & Regexes (aligned with markdown_notepad.py / export_manager.py)
# ---------------------------------------------------------------------------

_DOC_LAYOUT_RE = re.compile(r'^\s*<!--\s*doc-layout\s*:\s*(.*?)\s*-->\s*$', re.IGNORECASE)
_PAGEBREAK_RE = re.compile(r'^\s*<!--\s*page-?break(?:\s*[:\s]\s*(.*?))?\s*-->\s*$', re.IGNORECASE)
_SECTIONBREAK_RE = re.compile(r'^\s*<!--\s*section-?break(?:\s*[:\s]\s*(.*?))?\s*-->\s*$', re.IGNORECASE)
_TABLE_STYLE_RE = re.compile(r'^\s*<!--\s*table-style\s*:\s*([A-Za-z0-9_-]+)\s*-->\s*$', re.IGNORECASE)
_INDENT_RE = re.compile(r'^\s*<!--\s*indent\s*:\s*(.*?)\s*-->\s*$', re.IGNORECASE)
_INDENT_PREFIX_RE = re.compile(r'^\s*<!--\s*indent\s*:\s*(.*?)\s*-->\s*', re.IGNORECASE)
_CAPTION_RE = re.compile(r'^\s*<!--\s*caption\s*:\s*([A-Za-z]+)\s*:\s*([^\s>]+?)\s*-->\s*(.*)$', re.IGNORECASE)
_SHAPE_RE = re.compile(r'^\s*<!--\s*shape\s*:\s*(\{.*?\})\s*-->\s*$', re.IGNORECASE)
_FENCE_OPEN_RE = re.compile(r'^ {0,3}(`{3,}|~{3,})(.*)$')

_PAGE_SIZE_CANON = {k.lower(): k for k in PAGE_DIMENSIONS}
_MARGIN_CANON = {k.lower(): k for k in MARGIN_INCHES}
_ORIENT_CANON = {'portrait': 'portrait', 'landscape': 'landscape'}

_SAFE_FONT_FAMILY_RE = re.compile(r'^[A-Za-z0-9 _\-]{1,60}$')

_MIME_BY_EXT = {
    '.png': 'image/png',
    '.jpg': 'image/jpeg',
    '.jpeg': 'image/jpeg',
    '.gif': 'image/gif',
    '.bmp': 'image/bmp',
    '.webp': 'image/webp',
    '.svg': 'image/svg+xml',
}

_INLINE_RE = re.compile(
    r'(?P<code2>``(?:(?!``)[^\n])+``)'
    r'|(?P<code1>`[^`\n]+`)'
    r'|(?P<cstart><!--\s*c:(?P<cstart_id>[A-Za-z0-9_-]+)\s*-->)'
    r'|(?P<cend><!--\s*/c:(?P<cend_id>[A-Za-z0-9_-]+)\s*-->)'
    r'|(?P<cross_ref><!--\s*ref\s*:\s*(?P<cref_id>[^\s>]+?)\s*-->(?P<cref_body>.*?)<!--\s*/ref\s*-->)'
    r'|(?P<img_md>!\[(?P<img_alt>[^\]]*)\]\((?P<img_src>[^)\n]+)\))'
    r'|(?P<link>\[(?P<link_txt>[^\]]+)\]\((?P<link_url>[^)\n]+)\))'
    r'|(?P<span_tag><span\s+style=(?P<span_q>["\'])(?P<span_style>(?:(?!(?P=span_q))[^\n])+)(?P=span_q)\s*>(?P<span_body>.*?)</span>)'
    r'|(?P<uline><u>(?P<uline_body>.*?)</u>)'
    r'|(?P<sup_tag><sup>(?P<sup_body>.*?)</sup>)'
    r'|(?P<sub_tag><sub>(?P<sub_body>.*?)</sub>)'
    r'|(?P<mark_html><mark>(?P<mark_html_body>.*?)</mark>)'
    r'|(?P<mark_md>==(?P<mark_md_body>[^=\n]+)==)'
    r'|(?P<strike>~~(?P<strike_body>.+?)~~)'
    r'|(?P<bi_star>\*\*\*(?P<bi_star_body>.+?)\*\*\*)'
    r'|(?P<bi_under>(?<!\w)___(?P<bi_under_body>.+?)___(?!\w))'
    r'|(?P<b_star>\*\*(?P<b_star_body>.+?)\*\*)'
    r'|(?P<b_under>(?<!\w)__(?P<b_under_body>.+?)__(?!\w))'
    r'|(?P<i_star>\*(?P<i_star_body>[^\*\n]+?)\*)'
    r'|(?P<i_under>(?<!\w)_(?P<i_under_body>[^_\n]+?)_(?!\w))'
    r'|(?P<math>(?<!\$)(?<!\\)\$(?!\$)(?!\s)(?P<math_body>[^$\n]+?)(?<!\s)(?<!\\)\$(?!\$)(?!\d))',
    re.IGNORECASE | re.DOTALL,
)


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
    m = re.fullmatch(r'#([0-9a-fA-F]{3}|[0-9a-fA-F]{6})', s)
    if not m:
        return None
    h = m.group(1).lower()
    if len(h) == 3:
        h = ''.join(ch * 2 for ch in h)
    return f'#{h}'


def _parse_doc_layout_header(md_text: str) -> Dict[str, Any]:
    setup = copy.deepcopy(DEFAULT_PAGE_SETUP)
    if not md_text:
        return setup
    lines = md_text.replace('\r\n', '\n').replace('\r', '\n').split('\n')
    for line in lines:
        m = _DOC_LAYOUT_RE.match(line)
        if not m:
            if line.strip():
                break
            continue
        body = (m.group(1) or '').strip()
        if body.startswith('{'):
            try:
                parsed_json = json.loads(body)
            except Exception:
                parsed_json = None
            if isinstance(parsed_json, dict):
                ps = str(parsed_json.get('page_size') or '').strip().lower()
                if ps in _PAGE_SIZE_CANON:
                    setup['page_size'] = _PAGE_SIZE_CANON[ps]
                mg = str(parsed_json.get('margin') or '').strip().lower()
                if mg in _MARGIN_CANON:
                    setup['margin'] = _MARGIN_CANON[mg]
                ori = str(parsed_json.get('orientation') or '').strip().lower()
                if ori in _ORIENT_CANON:
                    setup['orientation'] = _ORIENT_CANON[ori]
                if 'type' in parsed_json:
                    setup['type'] = str(parsed_json['type']).strip().lower()
                if 'paginated' in parsed_json:
                    setup['paginated'] = bool(parsed_json['paginated'])
                if 'columns' in parsed_json:
                    try:
                        setup['columns'] = max(1, min(3, int(parsed_json['columns'])))
                    except (TypeError, ValueError):
                        pass
                if 'different_first_page' in parsed_json:
                    setup['different_first_page'] = bool(parsed_json['different_first_page'])
                if 'header_text' in parsed_json:
                    setup['header_text'] = str(parsed_json.get('header_text') or '')
                if 'footer_text' in parsed_json:
                    setup['footer_text'] = str(parsed_json.get('footer_text') or '')
                if 'show_page_numbers' in parsed_json:
                    setup['show_page_numbers'] = bool(parsed_json['show_page_numbers'])
                for mk in ('margin_left_in', 'margin_right_in', 'margin_top_in', 'margin_bottom_in'):
                    if parsed_json.get(mk) is not None:
                        try:
                            vf = float(parsed_json[mk])
                            if vf > 0:
                                setup[mk] = round(vf, 4)
                        except (TypeError, ValueError):
                            pass
                break
        for km in re.finditer(r'([a-zA-Z_][a-zA-Z0-9_-]*)\s*=\s*(?:"([^"]*)"|\'([^\']*)\'|([^,;\s]+))', body):
            key = km.group(1).strip().lower()
            val = (
                km.group(2) if km.group(2) is not None
                else (km.group(3) if km.group(3) is not None else (km.group(4) or ''))
            ).strip()
            vl = val.lower()
            if key in ('page_size', 'size') and vl in _PAGE_SIZE_CANON:
                setup['page_size'] = _PAGE_SIZE_CANON[vl]
            elif key == 'margin' and vl in _MARGIN_CANON:
                setup['margin'] = _MARGIN_CANON[vl]
            elif key == 'orientation' and vl in _ORIENT_CANON:
                setup['orientation'] = _ORIENT_CANON[vl]
            elif key == 'type':
                setup['type'] = vl
            elif key == 'paginated':
                if vl in ('true', '1', 'yes'):
                    setup['paginated'] = True
                elif vl in ('false', '0', 'no'):
                    setup['paginated'] = False
            elif key == 'line_spacing':
                try:
                    setup['line_spacing'] = max(1.0, min(3.0, float(val)))
                except ValueError:
                    pass
            elif key in ('columns', 'cols'):
                try:
                    setup['columns'] = max(1, min(3, int(float(val))))
                except ValueError:
                    pass
            elif key == 'different_first_page':
                if vl in ('true', '1', 'yes'):
                    setup['different_first_page'] = True
                elif vl in ('false', '0', 'no'):
                    setup['different_first_page'] = False
            elif key == 'header_text':
                setup['header_text'] = val
            elif key == 'footer_text':
                setup['footer_text'] = val
            elif key == 'show_page_numbers':
                if vl in ('true', '1', 'yes'):
                    setup['show_page_numbers'] = True
                elif vl in ('false', '0', 'no'):
                    setup['show_page_numbers'] = False
            elif key in ('margin_left_in', 'margin_right_in', 'margin_top_in', 'margin_bottom_in'):
                try:
                    vf = float(val)
                    if vf > 0:
                        setup[key] = round(vf, 4)
                except ValueError:
                    pass
        break
    return setup


def _extract_break_orientation(arg_str: str) -> Optional[str]:
    if not arg_str:
        return None
    om = re.search(r'orientation\s*=\s*(?:"([^"]*)"|\'([^\']*)\'|([^\s,;]+))', arg_str, re.IGNORECASE)
    if om:
        raw_ori = (om.group(1) or om.group(2) or om.group(3) or '').strip().lower()
        if raw_ori in _ORIENT_CANON:
            return _ORIENT_CANON[raw_ori]
        return None
    bm = re.search(r'\b(portrait|landscape)\b', arg_str, re.IGNORECASE)
    if bm:
        return _ORIENT_CANON[bm.group(1).lower()]
    return None


def _parse_pagebreak_directive(line: str) -> Optional[Dict[str, Any]]:
    m = _PAGEBREAK_RE.match(line or '')
    if not m:
        return None
    return {'orientation': _extract_break_orientation((m.group(1) or '').strip())}


def _parse_sectionbreak_directive(line: str) -> Optional[Dict[str, Any]]:
    m = _SECTIONBREAK_RE.match(line or '')
    if not m:
        return None
    arg_str = (m.group(1) or '').strip()
    orientation = _extract_break_orientation(arg_str) or 'portrait'
    cols = 1
    cm = re.search(r'(?:cols|columns)\s*=\s*(?:"([^"]*)"|\'([^\']*)\'|([^\s,;]+))', arg_str, re.IGNORECASE)
    if cm:
        raw_c = (cm.group(1) or cm.group(2) or cm.group(3) or '').strip()
        try:
            cols = max(1, min(3, int(float(raw_c))))
        except ValueError:
            cols = 1
    return {'orientation': orientation, 'columns': cols, 'breakType': 'nextPage'}


def _parse_shape_directive(line: str) -> Optional[Dict[str, Any]]:
    m = _SHAPE_RE.match(line or '')
    if not m:
        return None
    try:
        parsed = json.loads(m.group(1))
        if isinstance(parsed, dict):
            return normalize_shape_attrs(parsed)
    except (TypeError, ValueError):
        return None
    return None


def _parse_indent_args(arg_str: str) -> Dict[str, int]:
    res: Dict[str, int] = {}
    for km in re.finditer(r'(left|first)\s*=\s*(-?\d+)', arg_str or '', re.IGNORECASE):
        k = km.group(1).lower()
        v = int(km.group(2))
        if k == 'left' and v > 0:
            res['leftIndent'] = v
        elif k == 'first' and v != 0:
            res['firstLineIndent'] = v
    return res


def _parse_image_params(alt_text: str) -> Dict[str, Any]:
    res: Dict[str, Any] = {'alt': alt_text or '', 'width': None, 'height': None, 'align': None, 'wrap': None, 'caption': None, 'rotation': 0}
    if not alt_text or '|' not in alt_text:
        return res
    parts = alt_text.split('|')
    res['alt'] = parts[0].strip()
    param_str = '|'.join(parts[1:]).strip()
    kv_pattern = re.compile(r'(\w+)\s*=\s*(?:"([^"]*)"|\'([^\']*)\'|([^,;|]+))')
    kv_matches = list(kv_pattern.finditer(param_str))
    if kv_matches:
        for m in kv_matches:
            k = m.group(1).lower()
            v = (m.group(2) or m.group(3) or m.group(4) or '').strip()
            if k == 'width':
                dm = re.match(r'(\d+)', v)
                if dm:
                    res['width'] = int(dm.group(1))
            elif k == 'height':
                dm = re.match(r'(\d+)', v)
                if dm:
                    res['height'] = int(dm.group(1))
            elif k == 'align' and v.lower() in ('left', 'right', 'center'):
                res['align'] = v.lower()
            elif k == 'wrap' and v.lower() in ('block', 'left', 'right'):
                res['wrap'] = v.lower()
            elif k in ('rotate', 'rotation'):
                rm = re.match(r'(-?\d+)', v)
                if rm:
                    res['rotation'] = int(rm.group(1)) % 360
            elif k == 'caption':
                res['caption'] = v
    else:
        for token in [t.strip() for t in re.split(r'[,|]', param_str) if t.strip()]:
            m_dim = re.match(r'^(\d+)\s*[xX×]\s*(\d+)$', token)
            if m_dim:
                res['width'] = int(m_dim.group(1))
                res['height'] = int(m_dim.group(2))
                continue
            m_w = re.match(r'^(\d+)(?:px)?$', token)
            if m_w:
                res['width'] = int(m_w.group(1))
                continue
            if token.lower() in ('left', 'right', 'center'):
                res['align'] = token.lower()
                continue
            if token.lower() in ('wrap-left', 'wrap-right'):
                res['wrap'] = token.lower().split('-', 1)[1]
                continue
            if not res['caption']:
                res['caption'] = token
    return res


def _resolve_local_image_src(src: str, base_path: Optional[str]) -> str:
    s = (src or '').strip()
    if not s or s.startswith(('data:', 'http://', 'https://')):
        return s
    if not base_path:
        return s

    decoded = unquote(s)
    if decoded.startswith('file://'):
        decoded = decoded[7:]
        if os.name == 'nt' and decoded.startswith('/') and len(decoded) > 2 and decoded[2] == ':':
            decoded = decoded[1:]

    real_base = os.path.realpath(base_path)
    candidates: List[str] = []
    if os.path.isabs(decoded):
        candidates.append(decoded)
    else:
        candidates.append(os.path.join(base_path, decoded))
        candidates.append(os.path.join(base_path, os.path.basename(decoded)))
        if os.path.isdir(base_path):
            fname = os.path.basename(decoded)
            try:
                for entry in os.scandir(base_path):
                    if entry.is_dir() and (
                        entry.name.endswith('_assets')
                        or entry.name in ('assets', 'images', 'Images', 'media')
                    ):
                        candidates.append(os.path.join(entry.path, decoded))
                        candidates.append(os.path.join(entry.path, fname))
            except OSError:
                pass

    for cand in candidates:
        try:
            real_cand = os.path.realpath(cand)
            if not os.path.isabs(decoded) and os.path.isdir(real_base):
                if os.path.commonpath([real_base, real_cand]) != real_base:
                    continue
            if os.path.isfile(real_cand):
                ext = os.path.splitext(real_cand)[1].lower()
                if ext in _MIME_BY_EXT:
                    with open(real_cand, 'rb') as f:
                        raw = f.read()
                    mime = _MIME_BY_EXT[ext]
                    return f'data:{mime};base64,{base64.b64encode(raw).decode("ascii")}'
        except Exception:
            continue
    return s


def _make_image_node(src: str, alt_spec: str, base_path: Optional[str]) -> dict:
    params = _parse_image_params(alt_spec)
    resolved = _resolve_local_image_src(src, base_path)
    attrs: Dict[str, Any] = {'src': resolved}
    if params['alt']:
        attrs['alt'] = params['alt']
    if params['width']:
        attrs['width'] = params['width']
    if params['height']:
        attrs['height'] = params['height']
    if params['align']:
        attrs['align'] = params['align']
    if params['wrap']:
        attrs['wrap'] = params['wrap']
    if params['caption']:
        attrs['caption'] = params['caption']
    if params.get('rotation'):
        attrs['rotation'] = int(params['rotation']) % 360
    return {'type': 'image', 'attrs': attrs}


def _parse_html_img_tag(line_stripped: str) -> Optional[Tuple[str, str]]:
    m = re.match(r'^<img\s+([^>]*?)/?>$', line_stripped, re.IGNORECASE)
    if not m:
        return None
    attrs_str = m.group(1)
    attrs: Dict[str, str] = {}
    for am in re.finditer(r'([a-zA-Z_:][\w:.-]*)\s*=\s*(?:"([^"]*)"|\'([^\']*)\'|([^\s"\'>]+))', attrs_str):
        k = am.group(1).lower()
        v = am.group(2) if am.group(2) is not None else (am.group(3) if am.group(3) is not None else (am.group(4) or ''))
        attrs[k] = v.strip()
    src = attrs.get('src', '')
    if not src:
        return None
    alt_base = attrs.get('alt', '')
    params: List[str] = []
    if 'width' in attrs:
        params.append(f"width={attrs['width']}")
    if 'height' in attrs:
        params.append(f"height={attrs['height']}")
    if 'align' in attrs:
        params.append(f"align={attrs['align']}")
    cap = attrs.get('caption') or attrs.get('title')
    if cap:
        params.append(f'caption="{cap}"')
    alt_spec = '|'.join([alt_base] + params) if params else alt_base
    return src, alt_spec


def _parse_span_style_to_marks(style_str: str) -> List[dict]:
    marks: List[dict] = []
    ts_attrs: Dict[str, Any] = {}
    for decl in (style_str or '').split(';'):
        decl = decl.strip()
        if not decl or ':' not in decl:
            continue
        prop, val = decl.split(':', 1)
        prop = prop.strip().lower()
        val = val.strip()
        if prop == 'color':
            norm = _normalize_hex(val)
            if norm:
                ts_attrs['color'] = norm
        elif prop == 'background-color':
            norm = _normalize_hex(val)
            if norm:
                marks.append({'type': 'highlight', 'attrs': {'color': norm}})
        elif prop == 'font-family':
            fam = val.strip().strip('\'"').strip()
            if fam and _SAFE_FONT_FAMILY_RE.fullmatch(fam):
                ts_attrs['fontFamily'] = fam
        elif prop == 'font-size':
            m = re.fullmatch(r'(\d+(?:\.\d+)?)\s*(pt|px)?', val, re.IGNORECASE)
            if m:
                unit = (m.group(2) or 'pt').lower()
                ts_attrs['fontSize'] = f'{m.group(1)}{unit}'
        elif prop == 'text-decoration':
            tokens = val.lower().split()
            if 'underline' in tokens:
                marks.append({'type': 'underline'})
            if 'line-through' in tokens:
                marks.append({'type': 'strike'})
    if ts_attrs:
        marks.append({'type': 'textStyle', 'attrs': ts_attrs})
    return marks


def _marks_key(marks: List[dict]) -> str:
    return json.dumps(marks, sort_keys=True, ensure_ascii=False)


def _dedupe_marks(marks: List[dict]) -> List[dict]:
    seen = set()
    out: List[dict] = []
    for m in marks:
        k = _marks_key([m])
        if k not in seen:
            seen.add(k)
            out.append(m)
    return out


def _merge_inline(nodes: List[dict]) -> List[dict]:
    out: List[dict] = []
    for n in nodes:
        if n.get('type') == 'text':
            if not n.get('text'):
                continue
            marks = n.get('marks') or []
            if out and out[-1].get('type') == 'text' and _marks_key(out[-1].get('marks') or []) == _marks_key(marks):
                out[-1]['text'] += n['text']
                continue
            item: Dict[str, Any] = {'type': 'text', 'text': n['text']}
            if marks:
                item['marks'] = marks
            out.append(item)
        else:
            out.append(n)
    return out


def _parse_inline_md(
    text: str,
    base_path: Optional[str] = None,
    inherited_marks: Optional[List[dict]] = None,
    active_comments: Optional[List[str]] = None,
) -> List[dict]:
    if not text:
        return []
    base_marks = list(inherited_marks or [])
    comments_state = active_comments if active_comments is not None else []
    nodes: List[dict] = []

    def _emit_text(txt: str, extra: Optional[List[dict]] = None):
        if not txt:
            return
        all_marks = list(base_marks) + list(extra or [])
        for cid in comments_state:
            all_marks.append({'type': 'comment', 'attrs': {'commentId': cid}})
        node: Dict[str, Any] = {'type': 'text', 'text': txt}
        if all_marks:
            node['marks'] = _dedupe_marks(all_marks)
        nodes.append(node)

    pos = 0
    for m in _INLINE_RE.finditer(text):
        if m.start() > pos:
            _emit_text(text[pos:m.start()])

        kind = m.lastgroup
        if kind in ('code2', 'code1'):
            raw = m.group(kind)
            inner = raw[2:-2] if kind == 'code2' else raw[1:-1]
            _emit_text(inner, [{'type': 'code'}])
        elif kind == 'cstart':
            cid = m.group('cstart_id')
            if cid and cid not in comments_state:
                comments_state.append(cid)
        elif kind == 'cend':
            cid = m.group('cend_id')
            if cid and cid in comments_state:
                comments_state.remove(cid)
        elif kind == 'cross_ref':
            target_id = (m.group('cref_id') or '').strip()
            display = (m.group('cref_body') or '').strip()
            m_lbl = re.match(r'^\s*(Figure|Table|Equation)\b', display, re.IGNORECASE)
            label = m_lbl.group(1).capitalize() if m_lbl else 'Figure'
            nodes.append({
                'type': 'crossRef',
                'attrs': {
                    'targetId': target_id,
                    'label': label,
                    'display': display or target_id,
                },
            })
        elif kind == 'img_md':
            nodes.append(_make_image_node(m.group('img_src'), m.group('img_alt'), base_path))
        elif kind == 'link':
            link_mark = {'type': 'link', 'attrs': {'href': m.group('link_url').strip()}}
            nodes.extend(_parse_inline_md(m.group('link_txt'), base_path, base_marks + [link_mark], comments_state))
        elif kind == 'span_tag':
            span_marks = _parse_span_style_to_marks(m.group('span_style'))
            nodes.extend(_parse_inline_md(m.group('span_body'), base_path, base_marks + span_marks, comments_state))
        elif kind == 'uline':
            nodes.extend(_parse_inline_md(m.group('uline_body'), base_path, base_marks + [{'type': 'underline'}], comments_state))
        elif kind == 'sup_tag':
            nodes.extend(_parse_inline_md(m.group('sup_body'), base_path, base_marks + [{'type': 'superscript'}], comments_state))
        elif kind == 'sub_tag':
            nodes.extend(_parse_inline_md(m.group('sub_body'), base_path, base_marks + [{'type': 'subscript'}], comments_state))
        elif kind in ('mark_html', 'mark_md'):
            body = m.group('mark_html_body') if kind == 'mark_html' else m.group('mark_md_body')
            nodes.extend(_parse_inline_md(body, base_path, base_marks + [{'type': 'highlight', 'attrs': {'color': '#fef08a'}}], comments_state))
        elif kind == 'strike':
            nodes.extend(_parse_inline_md(m.group('strike_body'), base_path, base_marks + [{'type': 'strike'}], comments_state))
        elif kind in ('bi_star', 'bi_under'):
            body = m.group(f'{kind}_body')
            nodes.extend(_parse_inline_md(body, base_path, base_marks + [{'type': 'bold'}, {'type': 'italic'}], comments_state))
        elif kind in ('b_star', 'b_under'):
            body = m.group(f'{kind}_body')
            nodes.extend(_parse_inline_md(body, base_path, base_marks + [{'type': 'bold'}], comments_state))
        elif kind in ('i_star', 'i_under'):
            body = m.group(f'{kind}_body')
            nodes.extend(_parse_inline_md(body, base_path, base_marks + [{'type': 'italic'}], comments_state))
        elif kind == 'math':
            latex = m.group('math_body').strip()
            nodes.append({'type': 'mathInline', 'attrs': {'latex': latex}})

        pos = m.end()

    if pos < len(text):
        _emit_text(text[pos:])

    return _merge_inline(nodes)


def _split_md_table_row(line: str) -> List[str]:
    s = line.strip()
    if s.startswith('|'):
        s = s[1:]
    if s.endswith('|') and not s.endswith('\\|'):
        s = s[:-1]
    return [c.strip().replace(r'\|', '|') for c in re.split(r'(?<!\\)\|', s)]


def _is_md_table_sep(line: str) -> Optional[List[Optional[str]]]:
    if '|' not in line:
        return None
    cells = _split_md_table_row(line)
    while cells and not cells[-1].strip():
        cells.pop()
    if not cells:
        return None
    aligns: List[Optional[str]] = []
    for c in cells:
        cs = c.strip()
        if not re.fullmatch(r':?-{1,}:?', cs):
            return None
        if cs.startswith(':') and cs.endswith(':'):
            aligns.append('center')
        elif cs.endswith(':'):
            aligns.append('right')
        elif cs.startswith(':'):
            aligns.append('left')
        else:
            aligns.append(None)
    return aligns


_LIST_ITEM_RE = re.compile(r'^([ \t]*)(?:([-*+])|(\d+)[.)])\s+(.*)$')
_TASK_PREFIX_RE = re.compile(r'^\[([ xX])\]\s+(.*)$')


def _is_special_block_start(lines: List[str], idx: int) -> bool:
    line = lines[idx]
    stripped = line.strip()
    if not stripped:
        return True
    if _DOC_LAYOUT_RE.match(line) or comments_manager._DOC_COMMENTS_RE.match(line):
        return True
    if (
        _parse_pagebreak_directive(line) is not None
        or _SECTIONBREAK_RE.match(line)
        or _TABLE_STYLE_RE.match(line)
        or _INDENT_RE.match(line)
        or _CAPTION_RE.match(line)
        or _SHAPE_RE.match(line)
    ):
        return True
    if _FENCE_OPEN_RE.match(line):
        return True
    if re.match(r'^ {0,3}#{1,6}\s+', line):
        return True
    if re.match(r'^ {0,3}([-*_])(?:\s*\1){2,}\s*$', line):
        return True
    if stripped.startswith('$$'):
        return True
    if line.lstrip().startswith('>'):
        return True
    if re.match(r'^<div\s+align=["\'](?:left|center|right|justify)["\']\s*>', stripped, re.IGNORECASE):
        return True
    if stripped.lower() == '</div>':
        return True
    if _LIST_ITEM_RE.match(line):
        return True
    if re.match(r'^!\[([^\]]*)\]\(([^)\n]+)\)$', stripped) or _parse_html_img_tag(stripped) is not None:
        return True
    if '|' in line and idx + 1 < len(lines) and _is_md_table_sep(lines[idx + 1]) is not None:
        return True
    return False


def _parse_blocks(lines: List[str], base_path: Optional[str], active_comments: List[str]) -> List[dict]:
    blocks: List[dict] = []
    i = 0
    n = len(lines)
    pending_table_style: Optional[str] = None
    pending_indent: Optional[Dict[str, int]] = None
    cap_counters: Dict[str, int] = {}

    while i < n:
        line = lines[i]
        stripped = line.strip()

        if not stripped:
            i += 1
            continue

        # Table style directive for the immediately following pipe table
        m_ts = _TABLE_STYLE_RE.match(line)
        if m_ts:
            pending_table_style = _normalize_table_style(m_ts.group(1))
            i += 1
            continue

        # Indent directive for the immediately following paragraph/heading
        m_ind = _INDENT_RE.match(line)
        if m_ind:
            parsed_ind = _parse_indent_args(m_ind.group(1))
            if parsed_ind:
                pending_indent = parsed_ind
            i += 1
            continue

        active_table_style = pending_table_style
        pending_table_style = None
        active_indent = pending_indent
        pending_indent = None

        # Metadata directives (already parsed)
        if _DOC_LAYOUT_RE.match(line) or comments_manager._DOC_COMMENTS_RE.match(line):
            i += 1
            continue

        # Caption block
        m_cap = _CAPTION_RE.match(line)
        if m_cap:
            raw_lbl = m_cap.group(1).strip()
            label = raw_lbl.capitalize() if raw_lbl.lower() in ('figure', 'table', 'equation') else raw_lbl
            caption_id = m_cap.group(2).strip()
            rest = (m_cap.group(3) or '').strip()
            m_num = re.match(
                r'^(?:\*\*)?(Figure|Table|Equation)\s+(\d+)\s*(?:\*\*)?\s*:\s*(?:\*\*)?\s*(.*)$',
                rest,
                re.IGNORECASE,
            )
            if m_num:
                label = m_num.group(1).capitalize()
                number = int(m_num.group(2))
                body_str = m_num.group(3)
            else:
                number = cap_counters.get(label, 0) + 1
                body_str = rest
            cap_counters[label] = max(cap_counters.get(label, 0), number)
            cap_node: Dict[str, Any] = {
                'type': 'caption',
                'attrs': {
                    'label': label,
                    'captionId': caption_id,
                    'number': number,
                },
            }
            inl_cap = _parse_inline_md(body_str, base_path, active_comments=active_comments)
            if inl_cap:
                cap_node['content'] = inl_cap
            blocks.append(cap_node)
            i += 1
            continue

        # Shape / line block directive
        sh_attrs = _parse_shape_directive(line)
        if sh_attrs is not None:
            blocks.append({'type': 'shapeBlock', 'attrs': sh_attrs})
            i += 1
            continue

        # Section break
        sb = _parse_sectionbreak_directive(line)
        if sb is not None:
            blocks.append({'type': 'sectionBreak', 'attrs': sb})
            i += 1
            continue

        # Page break
        pb = _parse_pagebreak_directive(line)
        if pb is not None:
            if pb['orientation'] in ('portrait', 'landscape'):
                blocks.append({
                    'type': 'sectionBreak',
                    'attrs': {'orientation': pb['orientation'], 'breakType': 'nextPage'},
                })
            else:
                blocks.append({'type': 'pageBreak'})
            i += 1
            continue

        # Code fence
        m_fence = _FENCE_OPEN_RE.match(line)
        if m_fence:
            fence = m_fence.group(1)
            fchar, flen = fence[0], len(fence)
            info = (m_fence.group(2) or '').strip()
            if not (fchar == '`' and '`' in info):
                close_re = re.compile(rf'^ {0,3}{re.escape(fchar)}{{{flen},}}\s*$')
                code_lines: List[str] = []
                i += 1
                while i < n and not close_re.match(lines[i]):
                    code_lines.append(lines[i])
                    i += 1
                if i < n:
                    i += 1
                code_str = '\n'.join(code_lines)
                cb: Dict[str, Any] = {'type': 'codeBlock', 'attrs': {'language': info}}
                if code_str:
                    cb['content'] = [{'type': 'text', 'text': code_str}]
                blocks.append(cb)
                continue

        # Single-line <div align="...">...</div>
        m_sdiv = re.match(r'^\s*<div\s+align=["\'](left|center|right|justify)["\']\s*>(.*?)</div>\s*$', line, re.IGNORECASE)
        if m_sdiv:
            align_val = m_sdiv.group(1).lower()
            inner = m_sdiv.group(2).strip()
            if inner:
                inner_blks = _parse_blocks([inner], base_path, active_comments)
                for b in inner_blks:
                    if b.get('type') in ('paragraph', 'heading'):
                        b.setdefault('attrs', {})['textAlign'] = align_val
                        if active_indent:
                            b['attrs'].update(active_indent)
                            active_indent = None
                blocks.extend(inner_blks)
            i += 1
            continue

        # Multi-line <div align="..."> ... </div>
        m_odiv = re.match(r'^\s*<div\s+align=["\'](left|center|right|justify)["\']\s*>(.*)$', line, re.IGNORECASE)
        if m_odiv:
            align_val = m_odiv.group(1).lower()
            inner_lines: List[str] = []
            trailing = m_odiv.group(2).lstrip()
            if trailing.strip():
                inner_lines.append(trailing)
            i += 1
            while i < n:
                cur_line = lines[i]
                if cur_line.rstrip().lower().endswith('</div>'):
                    before = cur_line.rstrip()[:-6]
                    if before.strip():
                        inner_lines.append(before)
                    i += 1
                    break
                inner_lines.append(cur_line)
                i += 1
            inner_blks = _parse_blocks(inner_lines, base_path, active_comments)
            for b in inner_blks:
                if b.get('type') in ('paragraph', 'heading'):
                    b.setdefault('attrs', {})['textAlign'] = align_val
                    if active_indent:
                        b['attrs'].update(active_indent)
                        active_indent = None
            blocks.extend(inner_blks)
            continue

        if stripped.lower() == '</div>':
            i += 1
            continue

        # Display math $$...$$
        if stripped.startswith('$$'):
            if stripped.endswith('$$') and len(stripped) > 4:
                expr = stripped[2:-2].strip()
                i += 1
            else:
                mlines = [stripped[2:].strip()] if stripped[2:].strip() else []
                i += 1
                while i < n and not lines[i].strip().endswith('$$'):
                    mlines.append(lines[i])
                    i += 1
                if i < n:
                    tail = lines[i].strip()[:-2].strip()
                    if tail:
                        mlines.append(tail)
                    i += 1
                expr = '\n'.join(mlines).strip()
            mb: Dict[str, Any] = {'type': 'mathBlock', 'attrs': {'latex': expr}}
            if expr:
                mb['content'] = [{'type': 'text', 'text': expr}]
            blocks.append(mb)
            continue

        # Heading
        m_head = re.match(r'^ {0,3}(#{1,6})\s+(.*)$', line)
        if m_head:
            level = len(m_head.group(1))
            h_text = re.sub(r'\s+#+\s*$', '', m_head.group(2).strip())
            h_attrs: Dict[str, Any] = {'level': level}
            if active_indent:
                h_attrs.update(active_indent)
            h_node: Dict[str, Any] = {'type': 'heading', 'attrs': h_attrs}
            inline = _parse_inline_md(h_text, base_path, active_comments=active_comments)
            if inline:
                h_node['content'] = inline
            blocks.append(h_node)
            i += 1
            continue

        # Horizontal rule
        if re.match(r'^ {0,3}([-*_])(?:\s*\1){2,}\s*$', line):
            blocks.append({'type': 'horizontalRule'})
            i += 1
            continue

        # Blockquote
        if line.lstrip().startswith('>'):
            bq_lines: List[str] = []
            while i < n and lines[i].lstrip().startswith('>'):
                stripped_q = lines[i].lstrip()[1:]
                if stripped_q.startswith(' '):
                    stripped_q = stripped_q[1:]
                bq_lines.append(stripped_q)
                i += 1
            inner_blks = _parse_blocks(bq_lines, base_path, active_comments)
            if not inner_blks:
                inner_blks = [{'type': 'paragraph'}]
            blocks.append({'type': 'blockquote', 'content': inner_blks})
            continue

        # Pipe table
        if '|' in line and i + 1 < n:
            col_aligns = _is_md_table_sep(lines[i + 1])
            if col_aligns is not None:
                hdr_cells = _split_md_table_row(line)
                i += 2
                body_rows: List[List[str]] = []
                while i < n and lines[i].strip() and '|' in lines[i] and not _FENCE_OPEN_RE.match(lines[i]):
                    body_rows.append(_split_md_table_row(lines[i]))
                    i += 1
                num_cols = max([len(col_aligns), len(hdr_cells)] + [len(r) for r in body_rows])
                hdr_cells = hdr_cells + [''] * (num_cols - len(hdr_cells))
                col_aligns_pad = col_aligns + [None] * (num_cols - len(col_aligns))

                def _build_cell(cell_txt: str, is_hdr: bool, align_val: Optional[str]) -> dict:
                    p_blk: Dict[str, Any] = {'type': 'paragraph'}
                    if align_val:
                        p_blk['attrs'] = {'textAlign': align_val}
                    inl = _parse_inline_md(cell_txt, base_path, active_comments=active_comments)
                    if inl:
                        p_blk['content'] = inl
                    return {'type': 'tableHeader' if is_hdr else 'tableCell', 'content': [p_blk]}

                pm_rows: List[dict] = [
                    {
                        'type': 'tableRow',
                        'content': [_build_cell(hdr_cells[c], True, col_aligns_pad[c]) for c in range(num_cols)],
                    }
                ]
                for row in body_rows:
                    padded = row + [''] * (num_cols - len(row))
                    pm_rows.append({
                        'type': 'tableRow',
                        'content': [_build_cell(padded[c], False, col_aligns_pad[c]) for c in range(num_cols)],
                    })
                tbl_node: Dict[str, Any] = {'type': 'table', 'content': pm_rows}
                if active_table_style is not None:
                    tbl_node['attrs'] = {'tableStyle': active_table_style}
                blocks.append(tbl_node)
                continue

        # Lists (bullet, ordered, task)
        m_li = _LIST_ITEM_RE.match(line)
        if m_li:
            list_stack: List[Tuple[int, str, dict]] = []

            def _push_item(indent_len: int, ltype: str, start_num: int, item_node: dict):
                while list_stack and list_stack[-1][0] > indent_len:
                    list_stack.pop()
                if list_stack and list_stack[-1][0] == indent_len and list_stack[-1][1] != ltype:
                    list_stack.pop()
                if not list_stack or list_stack[-1][0] < indent_len:
                    new_list: Dict[str, Any] = {'type': ltype, 'content': []}
                    if ltype == 'orderedList' and start_num != 1:
                        new_list['attrs'] = {'start': start_num}
                    if list_stack and list_stack[-1][2]['content']:
                        list_stack[-1][2]['content'][-1]['content'].append(new_list)
                    else:
                        blocks.append(new_list)
                    list_stack.append((indent_len, ltype, new_list))
                list_stack[-1][2]['content'].append(item_node)

            while i < n:
                cur_m = _LIST_ITEM_RE.match(lines[i])
                if not cur_m:
                    break
                indent_str, bullet_tok, num_tok, item_txt = cur_m.groups()
                indent_len = len(indent_str.replace('\t', '  '))
                m_task = _TASK_PREFIX_RE.match(item_txt) if bullet_tok else None
                if m_task:
                    ltype = 'taskList'
                    checked = m_task.group(1).lower() == 'x'
                    body_txt = m_task.group(2)
                    p_blk: Dict[str, Any] = {'type': 'paragraph'}
                    inl = _parse_inline_md(body_txt, base_path, active_comments=active_comments)
                    if inl:
                        p_blk['content'] = inl
                    item_node: Dict[str, Any] = {
                        'type': 'taskItem',
                        'attrs': {'checked': checked},
                        'content': [p_blk],
                    }
                    _push_item(indent_len, ltype, 1, item_node)
                else:
                    ltype = 'orderedList' if num_tok is not None else 'bulletList'
                    start_n = int(num_tok) if num_tok is not None else 1
                    p_blk = {'type': 'paragraph'}
                    inl = _parse_inline_md(item_txt, base_path, active_comments=active_comments)
                    if inl:
                        p_blk['content'] = inl
                    item_node = {'type': 'listItem', 'content': [p_blk]}
                    _push_item(indent_len, ltype, start_n, item_node)
                i += 1
            continue

        # Standalone Markdown or HTML image
        m_img = re.match(r'^!\[([^\]]*)\]\(([^)\n]+)\)$', stripped)
        if m_img:
            blocks.append(_make_image_node(m_img.group(2), m_img.group(1), base_path))
            i += 1
            continue

        html_img = _parse_html_img_tag(stripped)
        if html_img:
            blocks.append(_make_image_node(html_img[0], html_img[1], base_path))
            i += 1
            continue

        # Paragraph
        para_lines: List[str] = []
        while i < n and not _is_special_block_start(lines, i):
            para_lines.append(lines[i])
            i += 1
        if not para_lines and i < n and lines[i].strip():
            para_lines.append(lines[i])
            i += 1

        if para_lines:
            p_attrs: Dict[str, Any] = dict(active_indent or {})
            m_ipref = _INDENT_PREFIX_RE.match(para_lines[0])
            if m_ipref:
                p_attrs.update(_parse_indent_args(m_ipref.group(1)))
                para_lines[0] = para_lines[0][m_ipref.end():]
            inline_all: List[dict] = []
            prev_hard_br = False
            for p_idx, pline in enumerate(para_lines):
                hard_br = pline.endswith('  ') or pline.endswith('\\')
                clean_pl = pline[:-1] if pline.endswith('\\') else pline.rstrip()
                if p_idx > 0:
                    if prev_hard_br:
                        inline_all.append({'type': 'hardBreak'})
                    else:
                        inline_all.append({'type': 'text', 'text': ' '})
                inline_all.extend(_parse_inline_md(clean_pl.lstrip() if p_idx > 0 else clean_pl, base_path, active_comments=active_comments))
                prev_hard_br = hard_br
            p_node: Dict[str, Any] = {'type': 'paragraph'}
            if p_attrs:
                p_node['attrs'] = p_attrs
            merged = _merge_inline(inline_all)
            if merged:
                p_node['content'] = merged
            blocks.append(p_node)

    return blocks


def markdown_to_prosemirror(md_text: str, base_path: Optional[str] = None) -> dict:
    """Parse Markdown text into {'doc': ProseMirror doc, 'comments': threads, 'page_setup': setup_dict}."""
    raw = (md_text or '').replace('\r\n', '\n').replace('\r', '\n')
    page_setup = _parse_doc_layout_header(raw)
    comments = comments_manager.parse_document_comments(raw)

    # Strip bottom doc-comments store line outside code fences while keeping inline comment markers
    kept_lines: List[str] = []
    for line, in_fence in comments_manager._iter_fence_states(raw.split('\n')):
        if not in_fence and comments_manager._DOC_COMMENTS_RE.match(line):
            continue
        kept_lines.append(line)

    active_comments: List[str] = []
    blocks = _parse_blocks(kept_lines, base_path, active_comments)
    if not blocks:
        blocks = [{'type': 'paragraph'}]

    return {
        'doc': {'type': 'doc', 'content': blocks},
        'comments': comments,
        'page_setup': page_setup,
    }


# ---------------------------------------------------------------------------
# ProseMirror -> Markdown Serializer
# ---------------------------------------------------------------------------

def _is_non_default_setup(page_setup: dict) -> bool:
    if not page_setup:
        return False
    try:
        cols = int(page_setup.get('columns') or 1)
    except (TypeError, ValueError):
        cols = 1
    return (
        str(page_setup.get('page_size') or 'Letter') != DEFAULT_PAGE_SETUP['page_size']
        or str(page_setup.get('orientation') or 'portrait') != DEFAULT_PAGE_SETUP['orientation']
        or str(page_setup.get('margin') or 'Normal') != DEFAULT_PAGE_SETUP['margin']
        or bool(page_setup.get('paginated', False))
        or str(page_setup.get('type') or 'continuous') != 'continuous'
        or cols != 1
        or bool(page_setup.get('different_first_page', False))
        or bool(str(page_setup.get('header_text') or '').strip())
        or bool(str(page_setup.get('footer_text') or '').strip())
        or (page_setup.get('show_page_numbers') is False)
        or page_setup.get('margin_left_in') is not None
        or page_setup.get('margin_right_in') is not None
        or page_setup.get('margin_top_in') is not None
        or page_setup.get('margin_bottom_in') is not None
    )


def _format_doc_layout_line(page_setup: dict) -> str:
    ltype = str(page_setup.get('type') or 'continuous').strip().lower()
    ps = _PAGE_SIZE_CANON.get(str(page_setup.get('page_size') or 'Letter').strip().lower(), 'Letter')
    mg = _MARGIN_CANON.get(str(page_setup.get('margin') or 'Normal').strip().lower(), 'Normal')
    ori = _ORIENT_CANON.get(str(page_setup.get('orientation') or 'portrait').strip().lower(), 'portrait')
    pag = 'true' if page_setup.get('paginated', False) else 'false'
    parts = [
        f'type={ltype}',
        f'page_size={ps}',
        f'margin={mg}',
        f'orientation={ori}',
        f'paginated={pag}',
    ]
    try:
        cols = max(1, min(3, int(page_setup.get('columns') or 1)))
    except (TypeError, ValueError):
        cols = 1
    if cols != 1:
        parts.append(f'columns={cols}')
    if page_setup.get('different_first_page'):
        parts.append('different_first_page=true')
    for key in ('margin_left_in', 'margin_right_in', 'margin_top_in', 'margin_bottom_in'):
        if page_setup.get(key) is not None:
            try:
                parts.append(f'{key}={float(page_setup[key]):g}')
            except (TypeError, ValueError):
                pass
    hdr_txt = str(page_setup.get('header_text') or '').strip()
    if hdr_txt:
        parts.append('header_text="' + hdr_txt.replace('"', "'") + '"')
    ftr_txt = str(page_setup.get('footer_text') or '').strip()
    if ftr_txt:
        parts.append('footer_text="' + ftr_txt.replace('"', "'") + '"')
    if page_setup.get('show_page_numbers') is False:
        parts.append('show_page_numbers=false')
    return f'<!-- doc-layout: {", ".join(parts)} -->'


def _format_inline_marks(txt: str, marks: List[dict]) -> str:
    if not txt:
        return ''
    has_code = any(m.get('type') == 'code' for m in marks)
    if has_code:
        tick = '``' if '`' in txt else '`'
        out = f'{tick}{txt}{tick}'
    else:
        out = txt

    # Apply formatting marks in consistent inner-to-outer order
    has_bold = any(m.get('type') == 'bold' for m in marks)
    has_italic = any(m.get('type') == 'italic' for m in marks)
    has_strike = any(m.get('type') == 'strike' for m in marks)
    has_uline = any(m.get('type') == 'underline' for m in marks)
    has_sup = any(m.get('type') == 'superscript' for m in marks)
    has_sub = any(m.get('type') == 'subscript' for m in marks)
    hl_mark = next((m for m in marks if m.get('type') == 'highlight'), None)
    ts_mark = next((m for m in marks if m.get('type') == 'textStyle'), None)
    link_mark = next((m for m in marks if m.get('type') == 'link'), None)

    if not has_code:
        if has_bold and has_italic:
            out = f'***{out}***'
        elif has_bold:
            out = f'**{out}**'
        elif has_italic:
            out = f'*{out}*'
    if has_strike:
        out = f'~~{out}~~'
    if has_uline:
        out = f'<u>{out}</u>'
    if has_sup:
        out = f'<sup>{out}</sup>'
    if has_sub:
        out = f'<sub>{out}</sub>'
    css_parts: List[str] = []
    if hl_mark is not None:
        hl_c = _normalize_hex((hl_mark.get('attrs') or {}).get('color'))
        if hl_c and hl_c != '#fef08a':
            css_parts.append(f'background-color:{hl_c}')
        else:
            out = f'=={out}=='
    if ts_mark is not None:
        attrs = ts_mark.get('attrs') or {}
        c = _normalize_hex(attrs.get('color'))
        if c:
            css_parts.append(f'color:{c}')
        fam = attrs.get('fontFamily')
        if isinstance(fam, str) and _SAFE_FONT_FAMILY_RE.fullmatch(fam):
            css_parts.append(f"font-family:'{fam}'")
        fs = attrs.get('fontSize')
        if fs:
            css_parts.append(f'font-size:{fs}')
    if css_parts:
        out = f'<span style="{";".join(css_parts)}">{out}</span>'
    if link_mark is not None:
        href = str((link_mark.get('attrs') or {}).get('href') or '')
        if href:
            out = f'[{out}]({href})'
    return out


def _serialize_image_md(attrs: dict) -> str:
    src = str(attrs.get('src') or '').strip()
    alt = str(attrs.get('alt') or '').strip()
    params: List[str] = []
    if attrs.get('width'):
        params.append(f"width={attrs['width']}")
    if attrs.get('height'):
        params.append(f"height={attrs['height']}")
    if attrs.get('align') in ('left', 'center', 'right'):
        params.append(f"align={attrs['align']}")
    if attrs.get('wrap') in ('left', 'right'):
        params.append(f"wrap={attrs['wrap']}")
    rot = int(attrs.get('rotation') or 0) % 360
    if rot:
        params.append(f"rotate={rot}")
    if attrs.get('caption'):
        params.append(f"caption=\"{attrs['caption']}\"")
    spec = '|'.join([alt] + params) if params else alt
    return f'![{spec}]({src})'


def _serialize_inline_nodes(
    nodes: List[dict],
    include_deleted: bool = False,
    include_comments: bool = True,
    footnotes_out: Optional[List[Tuple[str, str]]] = None,
) -> str:
    parts: List[str] = []
    active_comments: List[str] = []

    def _sync_comments(target: List[str]):
        if not include_comments:
            return
        for cid in reversed(list(active_comments)):
            if cid not in target:
                parts.append(f'<!-- /c:{cid} -->')
                active_comments.remove(cid)
        for cid in target:
            if cid not in active_comments:
                parts.append(f'<!-- c:{cid} -->')
                active_comments.append(cid)

    for node in nodes or ():
        if not isinstance(node, dict):
            continue
        ntype = node.get('type')
        marks = node.get('marks') or []
        has_del = any(m.get('type') == 'deletion' for m in marks)
        if has_del and not include_deleted:
            continue

        node_comments: List[str] = []
        if include_comments:
            for m in marks:
                if m.get('type') == 'comment':
                    cid = str((m.get('attrs') or {}).get('commentId') or '').strip()
                    if cid and cid not in node_comments:
                        node_comments.append(cid)
        _sync_comments(node_comments)

        if ntype == 'text':
            txt = node.get('text') or ''
            # Strip insertion transparently; keep other marks; if include_deleted and deleted, wrap ~~
            clean_marks = [m for m in marks if m.get('type') not in ('insertion', 'deletion', 'comment')]
            if has_del and include_deleted:
                clean_marks = clean_marks + [{'type': 'strike'}]
            parts.append(_format_inline_marks(txt, clean_marks))
        elif ntype == 'hardBreak':
            parts.append('  \n')
        elif ntype == 'mathInline':
            latex = (node.get('attrs') or {}).get('latex') or ''
            parts.append(f'${latex}$')
        elif ntype == 'image':
            parts.append(_serialize_image_md(node.get('attrs') or {}))
        elif ntype == 'crossRef':
            cr_attrs = node.get('attrs') or {}
            target_id = str(cr_attrs.get('targetId') or '').strip()
            display = str(cr_attrs.get('display') or cr_attrs.get('label') or target_id or '')
            parts.append(f'<!-- ref:{target_id} -->{display}<!-- /ref -->')
        elif ntype == 'footnote':
            fn_attrs = node.get('attrs') or {}
            raw_fid = str(
                fn_attrs.get('id')
                or fn_attrs.get('number')
                or ((len(footnotes_out) + 1) if footnotes_out is not None else 1)
            ).strip()
            fid = re.sub(r'[^A-Za-z0-9_-]', '-', raw_fid) or '1'
            parts.append(f'[^{fid}]')
            if footnotes_out is not None:
                footnotes_out.append((fid, str(fn_attrs.get('text') or '')))

    _sync_comments([])
    return ''.join(parts)


def _serialize_list_md(
    list_node: dict,
    depth: int,
    include_deleted: bool,
    include_comments: bool,
    footnotes_out: Optional[List[Tuple[str, str]]] = None,
) -> List[str]:
    ltype = list_node.get('type')
    start = int((list_node.get('attrs') or {}).get('start') or 1)
    indent = '  ' * depth
    lines: List[str] = []

    for idx, item in enumerate(list_node.get('content') or (), start=start):
        if not isinstance(item, dict):
            continue
        checked = bool((item.get('attrs') or {}).get('checked', False))
        if ltype == 'taskList':
            prefix = f'{indent}- [{"x" if checked else " "}] '
        elif ltype == 'orderedList':
            prefix = f'{indent}{idx}. '
        else:
            prefix = f'{indent}- '

        first_para = True
        for child in item.get('content') or ():
            ctype = child.get('type')
            if ctype in ('bulletList', 'orderedList', 'taskList'):
                lines.extend(_serialize_list_md(child, depth + 1, include_deleted, include_comments, footnotes_out))
            elif ctype == 'paragraph':
                txt = _serialize_inline_nodes(child.get('content') or [], include_deleted, include_comments, footnotes_out)
                if first_para:
                    lines.append(f'{prefix}{txt}')
                    first_para = False
                else:
                    lines.append(f'{indent}  {txt}')
        if first_para:
            lines.append(prefix.rstrip())
    return lines


def _serialize_table_md(
    table_node: dict,
    include_deleted: bool,
    include_comments: bool,
    footnotes_out: Optional[List[Tuple[str, str]]] = None,
) -> str:
    rows_pm = [r for r in (table_node.get('content') or []) if isinstance(r, dict) and r.get('type') == 'tableRow']
    if not rows_pm:
        return ''

    # Build rectangular grid accounting for colspan and rowspan
    grid: Dict[Tuple[int, int], Tuple[str, Optional[str]]] = {}
    num_rows = len(rows_pm)
    max_cols = 0

    for r_idx, row_node in enumerate(rows_pm):
        c_idx = 0
        for cell_node in row_node.get('content') or ():
            if not isinstance(cell_node, dict):
                continue
            while (r_idx, c_idx) in grid:
                c_idx += 1
            attrs = cell_node.get('attrs') or {}
            colspan = max(1, int(attrs.get('colspan') or 1))
            rowspan = max(1, int(attrs.get('rowspan') or 1))

            cell_parts: List[str] = []
            cell_align: Optional[str] = None
            for blk in cell_node.get('content') or ():
                if blk.get('type') in ('paragraph', 'heading'):
                    if cell_align is None:
                        cell_align = (blk.get('attrs') or {}).get('textAlign')
                    t = _serialize_inline_nodes(blk.get('content') or [], include_deleted, include_comments, footnotes_out)
                    if t:
                        cell_parts.append(t)
            cell_text = ' '.join(cell_parts).replace('\n', ' ').replace('|', r'\|').strip()

            for dr in range(rowspan):
                for dc in range(colspan):
                    if r_idx + dr < num_rows:
                        val = cell_text if (dr == 0 and dc == 0) else ''
                        grid[(r_idx + dr, c_idx + dc)] = (val, cell_align if (dr == 0 and dc == 0) else None)
            c_idx += colspan
            max_cols = max(max_cols, c_idx)

    if max_cols <= 0:
        return ''

    out_lines: List[str] = []
    for r_idx in range(num_rows):
        row_strs = [grid.get((r_idx, c), ('', None))[0] for c in range(max_cols)]
        out_lines.append('| ' + ' | '.join(row_strs) + ' |')
        if r_idx == 0:
            seps: List[str] = []
            for c in range(max_cols):
                al = grid.get((0, c), ('', None))[1]
                if al == 'center':
                    seps.append(':---:')
                elif al == 'right':
                    seps.append('---:')
                elif al == 'left':
                    seps.append(':---')
                else:
                    seps.append('---')
            out_lines.append('| ' + ' | '.join(seps) + ' |')
    return '\n'.join(out_lines)


def _format_indent_prefix(attrs: dict) -> str:
    ind_parts: List[str] = []
    left_v = attrs.get('leftIndent')
    first_v = attrs.get('firstLineIndent')
    try:
        left_i = int(round(float(left_v))) if left_v is not None else 0
    except (TypeError, ValueError):
        left_i = 0
    try:
        first_i = int(round(float(first_v))) if first_v is not None else 0
    except (TypeError, ValueError):
        first_i = 0
    if left_i > 0:
        ind_parts.append(f'left={left_i}')
    if first_i != 0:
        ind_parts.append(f'first={first_i}')
    return f'<!-- indent:{",".join(ind_parts)} -->\n' if ind_parts else ''


def _serialize_blocks_md(
    blocks: List[dict],
    include_deleted: bool,
    include_comments: bool,
    footnotes_out: Optional[List[Tuple[str, str]]] = None,
) -> List[str]:
    out_blocks: List[str] = []
    cap_counters: Dict[str, int] = {}
    for node in blocks or ():
        if not isinstance(node, dict):
            continue
        ntype = node.get('type')
        attrs = node.get('attrs') or {}

        if ntype == 'heading':
            level = max(1, min(6, int(attrs.get('level') or 1)))
            txt = _serialize_inline_nodes(node.get('content') or [], include_deleted, include_comments, footnotes_out)
            line = f'{"#" * level} {txt}'.rstrip()
            align = attrs.get('textAlign')
            if align in ('center', 'right', 'justify'):
                line = f'<div align="{align}">{line}</div>'
            ind_pref = _format_indent_prefix(attrs)
            out_blocks.append(f'{ind_pref}{line}')

        elif ntype == 'paragraph':
            txt = _serialize_inline_nodes(node.get('content') or [], include_deleted, include_comments, footnotes_out)
            align = attrs.get('textAlign')
            if align in ('center', 'right', 'justify'):
                txt = f'<div align="{align}">{txt}</div>'
            ind_pref = _format_indent_prefix(attrs)
            out_blocks.append(f'{ind_pref}{txt}')

        elif ntype == 'blockquote':
            inner_blks = _serialize_blocks_md(node.get('content') or [], include_deleted, include_comments, footnotes_out)
            q_lines: List[str] = []
            for idx_b, ib in enumerate(inner_blks):
                if idx_b > 0:
                    q_lines.append('>')
                for ln in ib.split('\n'):
                    q_lines.append(f'> {ln}' if ln else '>')
            out_blocks.append('\n'.join(q_lines))

        elif ntype == 'codeBlock':
            lang = str(attrs.get('language') or '').strip()
            code_txt = ''.join(c.get('text', '') for c in (node.get('content') or []) if isinstance(c, dict))
            tick = '~~~~' if '```' in code_txt else '```'
            out_blocks.append(f'{tick}{lang}\n{code_txt}\n{tick}')

        elif ntype in ('bulletList', 'orderedList', 'taskList'):
            list_lines = _serialize_list_md(node, 0, include_deleted, include_comments, footnotes_out)
            if list_lines:
                out_blocks.append('\n'.join(list_lines))

        elif ntype == 'horizontalRule':
            out_blocks.append('---')

        elif ntype == 'pageBreak':
            ori = attrs.get('orientation')
            if ori in ('portrait', 'landscape'):
                out_blocks.append(f'<!-- sectionbreak orientation="{ori}" -->')
            else:
                out_blocks.append('<!-- pagebreak -->')

        elif ntype == 'sectionBreak':
            ori = attrs.get('orientation')
            if ori not in ('portrait', 'landscape'):
                ori = 'portrait'
            try:
                cols = max(1, min(3, int(attrs.get('columns') or 1)))
            except (TypeError, ValueError):
                cols = 1
            if cols > 1:
                out_blocks.append(f'<!-- section-break: {ori}, cols={cols} -->')
            else:
                out_blocks.append(f'<!-- sectionbreak orientation="{ori}" -->')

        elif ntype == 'caption':
            raw_lbl = str(attrs.get('label') or 'Figure').strip()
            label = raw_lbl.capitalize() if raw_lbl.lower() in ('figure', 'table', 'equation') else (raw_lbl or 'Figure')
            caption_id = str(attrs.get('captionId') or 'cap-1').strip()
            raw_num = attrs.get('number')
            if raw_num is not None:
                try:
                    num_val = max(1, int(raw_num))
                except (TypeError, ValueError):
                    num_val = cap_counters.get(label, 0) + 1
            else:
                num_val = cap_counters.get(label, 0) + 1
            cap_counters[label] = max(cap_counters.get(label, 0), num_val)
            body_txt = _serialize_inline_nodes(node.get('content') or [], include_deleted, include_comments, footnotes_out)
            if body_txt:
                out_blocks.append(f'<!-- caption:{label}:{caption_id} -->**{label} {num_val}:** {body_txt}')
            else:
                out_blocks.append(f'<!-- caption:{label}:{caption_id} -->**{label} {num_val}:**')

        elif ntype == 'tocBlock':
            toc_title = str(attrs.get('title') or 'Table of Contents').strip() or 'Table of Contents'
            raw_entries = attrs.get('entries') or []
            toc_lines = [f'## {toc_title}']
            for entry in raw_entries:
                if not isinstance(entry, dict):
                    continue
                etext = str(entry.get('text') or '').strip()
                if not etext:
                    continue
                try:
                    lvl = max(1, min(6, int(entry.get('level') or 1)))
                except (TypeError, ValueError):
                    lvl = 1
                toc_lines.append(f'{"  " * (lvl - 1)}- {etext}')
            out_blocks.append('\n'.join(toc_lines) if len(toc_lines) > 1 else '<!-- toc -->')

        elif ntype == 'image':
            out_blocks.append(_serialize_image_md(attrs))

        elif ntype == 'shapeBlock':
            clean_sh = normalize_shape_attrs(attrs)
            out_blocks.append(f"<!-- shape: {json.dumps(clean_sh, separators=(',', ':'), sort_keys=True)} -->")

        elif ntype == 'mathBlock':
            latex = attrs.get('latex') or ''.join(
                c.get('text', '') for c in (node.get('content') or []) if isinstance(c, dict)
            )
            out_blocks.append(f'$$\n{latex}\n$$')

        elif ntype == 'table':
            tbl_md = _serialize_table_md(node, include_deleted, include_comments, footnotes_out)
            if tbl_md:
                t_style = attrs.get('tableStyle')
                if isinstance(t_style, str):
                    t_style_l = t_style.strip().lower()
                    if t_style_l in VALID_TABLE_STYLES and t_style_l != 'modern':
                        tbl_md = f'<!-- table-style: {t_style_l} -->\n{tbl_md}'
                out_blocks.append(tbl_md)

    return out_blocks


def prosemirror_to_markdown(
    payload: dict,
    include_deleted: bool = False,
    include_comments: bool = True,
) -> str:
    """Serialize a ProseMirror payload {'doc', 'comments', 'page_setup'} back to Markdown."""
    if isinstance(payload, dict) and 'doc' in payload:
        doc_node = payload.get('doc') or {}
        comments = payload.get('comments') or []
        page_setup = payload.get('page_setup') or {}
    else:
        doc_node = payload or {}
        comments = []
        page_setup = {}

    parts: List[str] = []
    if _is_non_default_setup(page_setup):
        parts.append(_format_doc_layout_line(page_setup))

    blocks = doc_node.get('content') if isinstance(doc_node, dict) else []
    footnotes_out: List[Tuple[str, str]] = []
    body_blocks = _serialize_blocks_md(blocks or [], include_deleted, include_comments, footnotes_out)
    parts.extend(body_blocks)

    if footnotes_out:
        fn_lines: List[str] = []
        seen_fn_ids: set = set()
        for fid, ftext in footnotes_out:
            if fid in seen_fn_ids:
                continue
            seen_fn_ids.add(fid)
            clean_ftext = ' '.join(str(ftext or '').splitlines()).strip()
            fn_lines.append(f'[^{fid}]: {clean_ftext}')
        if fn_lines:
            parts.append('\n'.join(fn_lines))

    md_text = '\n\n'.join(parts)
    if md_text and not md_text.endswith('\n'):
        md_text += '\n'

    if include_comments and comments:
        md_text = comments_manager.update_document_comments_store(md_text, comments)

    return md_text


# ---------------------------------------------------------------------------
# Universal Importer
# ---------------------------------------------------------------------------

def import_any_document_to_prosemirror(filepath: str) -> dict:
    """Import .docx, .md/.markdown/.txt, or any MarkItDown-supported file into ProseMirror payload."""
    if not filepath or not os.path.isfile(filepath):
        raise FileNotFoundError(f'Document file not found: {filepath}')

    ext = os.path.splitext(filepath)[1].lower()
    base_dir = os.path.dirname(os.path.abspath(filepath))

    if ext == '.docx':
        return docx_to_prosemirror(filepath)

    if ext in ('.md', '.markdown', '.txt'):
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                text = f.read()
            return markdown_to_prosemirror(text, base_path=base_dir)
        except UnicodeDecodeError:
            from importlib.util import find_spec
            if find_spec('markitdown') is None:
                with open(filepath, 'r', encoding='utf-8', errors='replace') as f:
                    text = f.read()
                return markdown_to_prosemirror(text, base_path=base_dir)

    try:
        from markitdown import MarkItDown
        MARKITDOWN_AVAILABLE = True
    except ImportError:
        MarkItDown = None  # type: ignore
        MARKITDOWN_AVAILABLE = False

    try:
        from document_image_extractor import DocumentImageExtractor
        IMAGE_EXTRACTOR_AVAILABLE = True
    except ImportError:
        DocumentImageExtractor = None  # type: ignore
        IMAGE_EXTRACTOR_AVAILABLE = False
    if not MARKITDOWN_AVAILABLE:
        raise RuntimeError(f"MarkItDown is required to import '{ext}' files.")

    md_converter = MarkItDown(enable_plugins=False)
    res = md_converter.convert(filepath)
    md_text = res.text_content or ''
    eff_base = base_dir

    if IMAGE_EXTRACTOR_AVAILABLE and DocumentImageExtractor.can_extract(filepath):
        processed_md, _, assets_dir = DocumentImageExtractor.extract_and_integrate(
            filepath, raw_markdown=md_text, clean_text=True
        )
        if processed_md and processed_md.strip():
            md_text = processed_md
        if assets_dir and os.path.isdir(assets_dir):
            eff_base = assets_dir
    elif TEXT_CLEANER_AVAILABLE and md_text.strip():
        md_text = clean_document(md_text)

    return markdown_to_prosemirror(md_text, base_path=eff_base)
