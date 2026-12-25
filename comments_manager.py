"""Word/OOXML comment extraction, Markdown storage, DOCX round-trip injection, and sidebar UI."""

from datetime import datetime, timezone
import getpass
import json
import os
import re
import shutil
import tempfile
try:
    import tkinter as tk
    from tkinter import simpledialog, ttk
    TKINTER_AVAILABLE = True
except ImportError:
    tk = None
    simpledialog = None
    ttk = None
    TKINTER_AVAILABLE = False

_TK_FRAME_BASE = ttk.Frame if TKINTER_AVAILABLE else object
from typing import Callable, Dict, Iterable, List, Optional, Tuple
import zipfile

from lxml import etree


# ---------------------------------------------------------------------------
# Regex Constants & XML Namespaces
# ---------------------------------------------------------------------------

_DOC_COMMENTS_RE = re.compile(
    r'^\s*<!--\s*doc-comments\s*:\s*(\{.*?\})\s*-->\s*$',
    re.IGNORECASE,
)
_INLINE_COMMENT_START_RE = re.compile(r'<!--\s*c:([A-Za-z0-9_-]+)\s*-->')
_INLINE_COMMENT_END_RE = re.compile(r'<!--\s*/c:([A-Za-z0-9_-]+)\s*-->')
_INLINE_COMMENT_ANY_RE = re.compile(r'<!--\s*(/?)c:([A-Za-z0-9_-]+)\s*-->')

_FENCE_LINE_RE = re.compile(r'^ {0,3}(`{3,}|~{3,})(.*)$')
_HTML_COMMENT_RE = re.compile(r'<!--.*?-->')
_HTML_TAG_RE = re.compile(r'<[^>]+>')
_MD_LINK_URL_RE = re.compile(r'\]\([^)]*\)')

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
W15_NS = "http://schemas.microsoft.com/office/2012/wordml"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"

_COMMENTS_CT = (
    "application/vnd.openxmlformats-officedocument"
    ".wordprocessingml.comments+xml"
)
_COMMENTS_EXT_CT = (
    "application/vnd.openxmlformats-officedocument"
    ".wordprocessingml.commentsExtended+xml"
)
_COMMENTS_REL = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
)
_COMMENTS_EXT_REL = (
    "http://schemas.microsoft.com/office/2011/relationships/commentsExtended"
)


# ---------------------------------------------------------------------------
# Pure Markdown Comment Helpers
# ---------------------------------------------------------------------------

def _iter_fence_states(lines: Iterable[str]):
    """Yield ``(line, in_fence)`` tracking CommonMark backtick/tilde code fences."""
    fence_char: Optional[str] = None
    fence_len = 0
    for line in lines:
        m = _FENCE_LINE_RE.match(line.rstrip('\r\n'))
        if fence_char is None:
            if m:
                marker, info = m.group(1), m.group(2)
                if marker[0] == '~' or '`' not in info:
                    fence_char = marker[0]
                    fence_len = len(marker)
                    yield line, True
                    continue
            yield line, False
        else:
            yield line, True
            if m:
                marker, rest = m.group(1), m.group(2)
                if marker[0] == fence_char and len(marker) >= fence_len and rest.strip() == '':
                    fence_char = None
                    fence_len = 0


def make_initials(author: str) -> str:
    """Derive 1-3 uppercase initials from words of ``author`` (fallback ``'U'``)."""
    words = re.findall(r'[A-Za-z0-9]+', author or '')
    initials = ''.join(w[0].upper() for w in words[:3])
    return initials or 'U'


def now_iso_utc() -> str:
    """Return current UTC timestamp formatted as ``YYYY-MM-DDTHH:MM:SSZ``."""
    return datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')


def next_comment_id(items: List[dict], prefix: str = 'c') -> str:
    """Return next unused sequential ID matching ``^{prefix}(\\d+)$``."""
    pat = re.compile(rf'^{re.escape(prefix)}(\d+)$')
    used = set()
    for item in items or ():
        if isinstance(item, dict):
            m = pat.match(str(item.get('id', '')))
            if m:
                used.add(int(m.group(1)))
    num = 1
    while num in used:
        num += 1
    return f'{prefix}{num}'


def _normalize_reply(raw: dict, existing: List[dict]) -> dict:
    """Return a canonical reply dictionary."""
    author = str(raw.get('author') or '')
    initials = str(raw.get('initials') or '') or make_initials(author)
    rid = str(raw.get('id') or '').strip() or next_comment_id(existing, 'r')
    return {
        'id': rid,
        'author': author,
        'initials': initials,
        'date': str(raw.get('date') or ''),
        'text': str(raw.get('text') or ''),
    }


def _normalize_thread(raw: dict, existing: List[dict]) -> dict:
    """Return a canonical thread dictionary."""
    author = str(raw.get('author') or '')
    initials = str(raw.get('initials') or '') or make_initials(author)
    tid = str(raw.get('id') or '').strip() or next_comment_id(existing, 'c')
    replies: List[dict] = []
    raw_replies = raw.get('replies')
    if isinstance(raw_replies, list):
        for r in raw_replies:
            if isinstance(r, dict):
                replies.append(_normalize_reply(r, replies))
    return {
        'id': tid,
        'author': author,
        'initials': initials,
        'date': str(raw.get('date') or ''),
        'text': str(raw.get('text') or ''),
        'quote': str(raw.get('quote') or ''),
        'context': str(raw.get('context') or ''),
        'in_table': bool(raw.get('in_table', False)),
        'resolved': bool(raw.get('resolved', False)),
        'replies': replies,
    }


def parse_document_comments(md_text: str) -> List[dict]:
    """Parse canonical ``<!-- doc-comments: {...} -->`` threads outside code fences."""
    if not md_text:
        return []
    threads: List[dict] = []
    for line, in_fence in _iter_fence_states(md_text.splitlines()):
        if in_fence:
            continue
        m = _DOC_COMMENTS_RE.match(line)
        if not m:
            continue
        try:
            payload = json.loads(m.group(1))
        except (ValueError, TypeError):
            continue
        if not isinstance(payload, dict):
            continue
        raw_threads = payload.get('threads')
        if not isinstance(raw_threads, list):
            continue
        for raw in raw_threads:
            if isinstance(raw, dict):
                threads.append(_normalize_thread(raw, threads))
    return threads


def serialize_document_comments_line(threads: List[dict]) -> str:
    """Serialize comment threads into a single HTML-safe ``doc-comments`` line."""
    if not threads:
        return ''
    normalized: List[dict] = []
    for t in threads:
        if isinstance(t, dict):
            normalized.append(_normalize_thread(t, normalized))
    if not normalized:
        return ''
    payload = {'v': 1, 'threads': normalized}
    payload_json = json.dumps(payload, ensure_ascii=False, separators=(',', ':'))
    payload_json = payload_json.replace('--', r'\u002d\u002d')
    return f"<!-- doc-comments: {payload_json} -->"


def update_document_comments_store(md_text: str, threads: List[dict]) -> str:
    """Replace or remove the ``doc-comments`` store line outside code fences."""
    had_trailing_nl = md_text.endswith('\n')
    kept: List[str] = []
    for line, in_fence in _iter_fence_states(md_text.splitlines()):
        if not in_fence and _DOC_COMMENTS_RE.match(line):
            continue
        kept.append(line)
    while kept and not kept[-1].strip():
        kept.pop()
    body = '\n'.join(kept)
    store_line = serialize_document_comments_line(threads)
    if store_line:
        if body:
            return f"{body}\n\n{store_line}\n"
        return f"{store_line}\n"
    if not body:
        return ''
    return f"{body}\n" if had_trailing_nl else body


def strip_comment_markers(
    md_text: str,
    remove_store: bool = True,
    target_id: Optional[str] = None,
) -> str:
    """Strip inline comment markers outside code fences.

    When ``target_id`` is provided, only ``<!-- c:{target_id} -->`` and
    ``<!-- /c:{target_id} -->`` tokens are removed and ``remove_store`` is ignored
    so the ``doc-comments`` metadata store remains intact.
    """
    if not md_text:
        return md_text
    had_trailing_nl = md_text.endswith('\n')
    token_re = (
        re.compile(rf'<!--\s*/?c:{re.escape(target_id)}\s*-->')
        if target_id is not None
        else _INLINE_COMMENT_ANY_RE
    )
    should_remove_store = bool(remove_store and target_id is None)
    out_lines: List[str] = []
    removed_store = False

    for line, in_fence in _iter_fence_states(md_text.splitlines()):
        if in_fence:
            out_lines.append(line)
            continue
        if should_remove_store and _DOC_COMMENTS_RE.match(line):
            removed_store = True
            continue
        out_lines.append(token_re.sub('', line))

    if removed_store:
        while out_lines and not out_lines[-1].strip():
            out_lines.pop()

    if not out_lines:
        return ''
    result = '\n'.join(out_lines)
    return f"{result}\n" if had_trailing_nl else result


def _normalize_for_quote_search(text: str) -> str:
    """Normalize text by removing comment tokens, emphasis chars, and collapsing spaces."""
    cleaned = _INLINE_COMMENT_ANY_RE.sub('', text or '')
    cleaned = re.sub(r'[*_`]+', '', cleaned)
    return re.sub(r'\s+', ' ', cleaned).strip().lower()


def find_comment_anchor_line(md_text: str, thread: dict) -> Optional[int]:
    """Return 1-based line number anchoring ``thread`` outside fenced code blocks."""
    if not md_text or not isinstance(thread, dict):
        return None
    lines = md_text.splitlines()
    tid = str(thread.get('id') or '').strip()
    if tid:
        start_re = re.compile(rf'<!--\s*c:{re.escape(tid)}\s*-->')
        for idx, (line, in_fence) in enumerate(_iter_fence_states(lines), start=1):
            if not in_fence and start_re.search(line):
                return idx

    norm_quote = _normalize_for_quote_search(str(thread.get('quote') or ''))
    if not norm_quote:
        return None
    for idx, (line, in_fence) in enumerate(_iter_fence_states(lines), start=1):
        if in_fence:
            continue
        if norm_quote in _normalize_for_quote_search(line):
            return idx
    return None


# ---------------------------------------------------------------------------
# OOXML .docx Extractor
# ---------------------------------------------------------------------------

def _extract_paragraph_text(p_el: etree._Element) -> str:
    """Extract plain text from a ``<w:p>`` element inside a comment."""
    parts: List[str] = []
    for node in p_el.iter():
        tag = node.tag
        if tag == f'{{{W_NS}}}t':
            if node.text:
                parts.append(node.text)
        elif tag in (f'{{{W_NS}}}br', f'{{{W_NS}}}cr'):
            parts.append('\n')
        elif tag == f'{{{W_NS}}}tab':
            parts.append('\t')
        elif tag == f'{{{W_NS}}}noBreakHyphen':
            parts.append('-')
    return ''.join(parts)


def _walk_document_xml(root: etree._Element) -> Tuple[
    str,
    Dict[str, Tuple[int, int]],
    Dict[str, bool],
    Dict[str, int],
]:
    """Walk ``word/document.xml`` to capture comment quote spans, table flags, and order."""
    chunks: List[str] = []
    total_len = 0
    open_starts: Dict[str, int] = {}
    ranges: Dict[str, Tuple[int, int]] = {}
    in_table_map: Dict[str, bool] = {}
    doc_order_map: Dict[str, int] = {}

    def emit(txt: str):
        nonlocal total_len
        if txt:
            chunks.append(txt)
            total_len += len(txt)

    def walk(el: etree._Element, tbl_depth: int):
        tag = el.tag
        if tag == f'{{{W_NS}}}tbl':
            for child in el:
                walk(child, tbl_depth + 1)
            return
        if tag == f'{{{W_NS}}}commentRangeStart':
            cid = el.get(f'{{{W_NS}}}id')
            if cid is not None:
                if cid not in open_starts and cid not in ranges:
                    open_starts[cid] = total_len
                doc_order_map.setdefault(cid, len(doc_order_map))
                if tbl_depth > 0:
                    in_table_map[cid] = True
            return
        if tag == f'{{{W_NS}}}commentRangeEnd':
            cid = el.get(f'{{{W_NS}}}id')
            if cid is not None:
                start_off = open_starts.pop(cid, None)
                if start_off is not None:
                    ranges[cid] = (start_off, total_len)
            return
        if tag == f'{{{W_NS}}}commentReference':
            cid = el.get(f'{{{W_NS}}}id')
            if cid is not None:
                doc_order_map.setdefault(cid, len(doc_order_map))
                if tbl_depth > 0:
                    in_table_map[cid] = True
                if cid not in open_starts and cid not in ranges:
                    ranges[cid] = (total_len, total_len)
            return
        if tag == f'{{{W_NS}}}t':
            emit(el.text or '')
            return
        if tag == f'{{{W_NS}}}tab':
            emit('\t')
            return
        if tag in (f'{{{W_NS}}}br', f'{{{W_NS}}}cr'):
            emit('\n')
            return
        if tag == f'{{{W_NS}}}noBreakHyphen':
            emit('-')
            return
        if tag in (f'{{{W_NS}}}instrText', f'{{{W_NS}}}delText'):
            return

        before_len = total_len
        for child in el:
            walk(child, tbl_depth)
        if tag == f'{{{W_NS}}}p' and total_len > before_len:
            if not chunks[-1].endswith((' ', '\n', '\t')):
                emit(' ')

    walk(root, 0)
    for cid, start_off in open_starts.items():
        ranges[cid] = (start_off, total_len)
    return ''.join(chunks), ranges, in_table_map, doc_order_map


def extract_docx_comments(docx_path: str) -> List[dict]:
    """Extract Word comments and threaded replies from a ``.docx`` file."""
    if not docx_path or not os.path.isfile(docx_path):
        return []
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    try:
        with zipfile.ZipFile(docx_path, 'r') as zf:
            names = set(zf.namelist())
            if 'word/comments.xml' not in names:
                return []
            comments_root = etree.fromstring(zf.read('word/comments.xml'), parser)

            ext_by_para: Dict[str, Tuple[Optional[str], bool]] = {}
            if 'word/commentsExtended.xml' in names:
                ext_root = etree.fromstring(zf.read('word/commentsExtended.xml'), parser)
                for ex in ext_root.findall(f'.//{{{W15_NS}}}commentEx'):
                    pid = ex.get(f'{{{W15_NS}}}paraId')
                    if pid:
                        parent_pid = ex.get(f'{{{W15_NS}}}paraIdParent')
                        done = ex.get(f'{{{W15_NS}}}done', '0') in ('1', 'true', 'True')
                        ext_by_para[pid] = (parent_pid, done)

            doc_text = ''
            ranges: Dict[str, Tuple[int, int]] = {}
            in_table_map: Dict[str, bool] = {}
            doc_order_map: Dict[str, int] = {}
            if 'word/document.xml' in names:
                doc_root = etree.fromstring(zf.read('word/document.xml'), parser)
                doc_text, ranges, in_table_map, doc_order_map = _walk_document_xml(doc_root)
    except (zipfile.BadZipFile, OSError, etree.XMLSyntaxError, KeyError, ValueError):
        return []

    raw_comments: Dict[str, dict] = {}
    para_id_to_cid: Dict[str, str] = {}
    cid_para_ids: Dict[str, List[str]] = {}
    xml_order: List[str] = []

    for xml_idx, c_el in enumerate(comments_root.findall(f'.//{{{W_NS}}}comment')):
        cid = c_el.get(f'{{{W_NS}}}id')
        if cid is None:
            continue
        author = c_el.get(f'{{{W_NS}}}author') or 'Reviewer'
        date = c_el.get(f'{{{W_NS}}}date') or ''
        initials = c_el.get(f'{{{W_NS}}}initials') or make_initials(author)

        p_texts: List[str] = []
        p_ids: List[str] = []
        for p_el in c_el.findall(f'{{{W_NS}}}p'):
            p_texts.append(_extract_paragraph_text(p_el))
            pid = p_el.get(f'{{{W14_NS}}}paraId')
            if pid:
                para_id_to_cid[pid] = cid
                p_ids.append(pid)

        raw_comments[cid] = {
            'raw_id': cid,
            'author': author,
            'initials': initials,
            'date': date,
            'text': '\n'.join(p_texts),
            'xml_idx': xml_idx,
        }
        cid_para_ids[cid] = p_ids
        xml_order.append(cid)

    if not raw_comments:
        return []

    def _find_ext_entry(cid: str) -> Tuple[Optional[str], bool]:
        for pid in reversed(cid_para_ids.get(cid, [])):
            if pid in ext_by_para:
                return ext_by_para[pid]
        return None, False

    def _resolve_root(cid: str) -> str:
        cur = cid
        visited = {cur}
        while True:
            parent_pid, _ = _find_ext_entry(cur)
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
        root_cid = _resolve_root(cid)
        grouped.setdefault(root_cid, []).append(cid)

    ordered_roots = sorted(
        grouped.keys(),
        key=lambda rc: (
            doc_order_map.get(rc, 10**9),
            raw_comments[rc]['xml_idx'],
        ),
    )

    threads: List[dict] = []
    for t_idx, root_cid in enumerate(ordered_roots, start=1):
        root = raw_comments[root_cid]
        _, resolved = _find_ext_entry(root_cid)

        s, e = ranges.get(root_cid, (0, 0))
        quote = doc_text[s:e]
        prefix = doc_text[max(0, s - 40):s]
        suffix = doc_text[e:min(len(doc_text), e + 40)]
        context = f"{prefix}{quote}{suffix}".strip()

        reply_cids = [c for c in grouped[root_cid] if c != root_cid]
        reply_cids.sort(
            key=lambda rc: (
                raw_comments[rc]['date'] or '',
                doc_order_map.get(rc, 10**9),
                raw_comments[rc]['xml_idx'],
            )
        )
        replies = [
            {
                'id': f'r{r_idx}',
                'author': raw_comments[rc]['author'],
                'initials': raw_comments[rc]['initials'],
                'date': raw_comments[rc]['date'],
                'text': raw_comments[rc]['text'],
            }
            for r_idx, rc in enumerate(reply_cids, start=1)
        ]

        threads.append({
            'id': f'c{t_idx}',
            'author': root['author'],
            'initials': root['initials'],
            'date': root['date'],
            'text': root['text'],
            'quote': quote,
            'context': context,
            'in_table': bool(in_table_map.get(root_cid, False)),
            'resolved': bool(resolved),
            'replies': replies,
        })
    return threads


# ---------------------------------------------------------------------------
# Markdown Integration Helper
# ---------------------------------------------------------------------------

def _forbidden_spans(line: str) -> List[Tuple[int, int]]:
    """Return intervals on ``line`` inside comment markers, link URLs, or HTML tags."""
    spans: List[Tuple[int, int]] = []
    for pat in (_HTML_COMMENT_RE, _MD_LINK_URL_RE, _HTML_TAG_RE):
        for m in pat.finditer(line):
            spans.append((m.start(), m.end()))
    return spans


def _overlaps_forbidden(start: int, end: int, spans: List[Tuple[int, int]]) -> bool:
    return any(start < f_end and end > f_start for f_start, f_end in spans)


def _score_context_match(
    line: str,
    start: int,
    end: int,
    quote: str,
    context: str,
) -> float:
    """Score a candidate occurrence using surrounding context overlap and boundaries."""
    score = 0.0
    if line[start:end] == quote:
        score += 2.0
    left_ok = start == 0 or not line[start - 1].isalnum()
    right_ok = end == len(line) or not line[end].isalnum()
    if left_ok and right_ok:
        score += 1.5

    if context:
        ctx_norm = re.sub(r'\s+', ' ', context).strip().lower()
        before = _INLINE_COMMENT_ANY_RE.sub('', line[:start])
        after = _INLINE_COMMENT_ANY_RE.sub('', line[end:])
        window = re.sub(
            r'\s+',
            ' ',
            f"{before[-45:]}{line[start:end]}{after[:45]}",
        ).strip().lower()

        ctx_words = set(re.findall(r'\w+', ctx_norm))
        win_words = set(re.findall(r'\w+', window))
        if ctx_words and win_words:
            score += float(len(ctx_words & win_words))
        before_tail = re.sub(r'\s+', ' ', before[-20:]).strip().lower()
        after_head = re.sub(r'\s+', ' ', after[:20]).strip().lower()
        if len(before_tail) >= 3 and before_tail in ctx_norm:
            score += 5.0
        if len(after_head) >= 3 and after_head in ctx_norm:
            score += 5.0
    return score


def integrate_docx_comments_into_markdown(md_text: str, threads: List[dict]) -> str:
    """Inject inline comment markers where safe and store comment metadata."""
    if not threads:
        return md_text

    had_trailing_nl = md_text.endswith('\n')
    lines = md_text.splitlines()
    eligible_indices: List[int] = []
    for idx, (line, in_fence) in enumerate(_iter_fence_states(lines)):
        if in_fence:
            continue
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.startswith('|'):
            continue
        if stripped.startswith('<!--') and stripped.endswith('-->'):
            continue
        if stripped.startswith('![') or re.search(r'<img\b', stripped, re.IGNORECASE):
            continue
        eligible_indices.append(idx)

    for thread in threads:
        if not isinstance(thread, dict):
            continue
        if thread.get('in_table'):
            continue
        raw_quote = str(thread.get('quote') or '')
        quote = raw_quote.strip()
        if not quote or '\n' in quote:
            continue
        tid = str(thread.get('id') or '').strip()
        if not tid:
            continue

        words = quote.split()
        if not words:
            continue
        pat = re.compile(r'\s+'.join(re.escape(w) for w in words), re.IGNORECASE)
        context = str(thread.get('context') or '')

        candidates: List[Tuple[float, int, int, int]] = []
        for idx in eligible_indices:
            line = lines[idx]
            spans = _forbidden_spans(line)
            for m in pat.finditer(line):
                s, e = m.start(), m.end()
                if _overlaps_forbidden(s, e, spans):
                    continue
                score = _score_context_match(line, s, e, quote, context)
                candidates.append((score, -idx, s, e))

        if candidates:
            # Prefer highest score, then earliest line and earliest column.
            _, neg_idx, s, e = max(candidates, key=lambda item: (item[0], item[1], -item[2]))
            line_idx = -neg_idx
            line = lines[line_idx]
            matched = line[s:e]
            lines[line_idx] = (
                f"{line[:s]}<!-- c:{tid} -->{matched}<!-- /c:{tid} -->{line[e:]}"
            )

    updated = '\n'.join(lines)
    if updated and had_trailing_nl:
        updated += '\n'
    return update_document_comments_store(updated, threads)


# ---------------------------------------------------------------------------
# OOXML .docx Writer
# ---------------------------------------------------------------------------

def prepare_docx_comment_context(threads: List[dict]) -> dict:
    """Build OOXML numeric ID and ``paraId`` mappings for comment export."""
    id_map: Dict[str, List[str]] = {}
    records: List[dict] = []
    threads_by_id: Dict[str, dict] = {}
    num_counter = 0
    para_counter = 0x10000001

    for thread in threads or ():
        if not isinstance(thread, dict):
            continue
        tid = str(thread.get('id') or '').strip()
        if not tid:
            continue
        threads_by_id[tid] = thread
        done_str = '1' if thread.get('resolved') else '0'
        root_num_id = str(num_counter)
        num_counter += 1
        root_para_id = f"{para_counter:08X}"
        para_counter += 1
        num_ids = [root_num_id]

        author = str(thread.get('author') or 'Reviewer')
        records.append({
            'num_id': root_num_id,
            'para_id': root_para_id,
            'parent_para_id': None,
            'done': done_str,
            'author': author,
            'initials': str(thread.get('initials') or '') or make_initials(author),
            'date': str(thread.get('date') or ''),
            'text': str(thread.get('text') or ''),
        })

        for reply in thread.get('replies') or ():
            if not isinstance(reply, dict):
                continue
            r_num_id = str(num_counter)
            num_counter += 1
            r_para_id = f"{para_counter:08X}"
            para_counter += 1
            num_ids.append(r_num_id)

            r_author = str(reply.get('author') or 'Reviewer')
            records.append({
                'num_id': r_num_id,
                'para_id': r_para_id,
                'parent_para_id': root_para_id,
                'done': done_str,
                'author': r_author,
                'initials': str(reply.get('initials') or '') or make_initials(r_author),
                'date': str(reply.get('date') or ''),
                'text': str(reply.get('text') or ''),
            })

        id_map[tid] = num_ids

    return {
        'id_map': id_map,
        'records': records,
        'threads_by_id': threads_by_id,
        'started': set(),
        'anchored': set(),
    }


def _insert_comment_starts_into_p(p_el: etree._Element, num_ids: List[str]):
    """Insert ``<w:commentRangeStart>`` right after ``<w:pPr>`` (or index 0)."""
    ppr = p_el.find(f'{{{W_NS}}}pPr')
    idx = (list(p_el).index(ppr) + 1) if ppr is not None else 0
    for num_id in num_ids:
        start_el = etree.Element(f'{{{W_NS}}}commentRangeStart')
        start_el.set(f'{{{W_NS}}}id', num_id)
        p_el.insert(idx, start_el)
        idx += 1


def _append_comment_ends_to_p(p_el: etree._Element, num_ids: List[str]):
    """Append ``<w:commentRangeEnd>`` and ``<w:commentReference>`` runs to ``p_el``."""
    for num_id in num_ids:
        end_el = etree.Element(f'{{{W_NS}}}commentRangeEnd')
        end_el.set(f'{{{W_NS}}}id', num_id)
        p_el.append(end_el)

        run_el = etree.Element(f'{{{W_NS}}}r')
        ref_el = etree.SubElement(run_el, f'{{{W_NS}}}commentReference')
        ref_el.set(f'{{{W_NS}}}id', num_id)
        p_el.append(run_el)


def append_docx_comment_start(paragraph, thread_id: str, comment_ctx: dict):
    """Append ``<w:commentRangeStart>`` markers onto ``paragraph._p``."""
    num_ids = (comment_ctx or {}).get('id_map', {}).get(thread_id)
    if not num_ids:
        return
    p_el = paragraph._p
    for num_id in num_ids:
        start_el = etree.Element(f'{{{W_NS}}}commentRangeStart')
        start_el.set(f'{{{W_NS}}}id', num_id)
        p_el.append(start_el)
    comment_ctx['started'].add(thread_id)


def append_docx_comment_end(paragraph, thread_id: str, comment_ctx: dict):
    """Close ``<w:commentRangeEnd>`` + reference on ``paragraph._p`` safely."""
    num_ids = (comment_ctx or {}).get('id_map', {}).get(thread_id)
    if not num_ids:
        return
    p_el = paragraph._p
    if thread_id not in comment_ctx['started'] and thread_id not in comment_ctx['anchored']:
        _insert_comment_starts_into_p(p_el, num_ids)
    _append_comment_ends_to_p(p_el, num_ids)
    comment_ctx['started'].discard(thread_id)
    comment_ctx['anchored'].add(thread_id)


def _collect_table_paragraphs(tables) -> list:
    """Recursively gather all cell paragraphs from ``python-docx`` tables."""
    paras = []
    for tbl in tables or ():
        for row in tbl.rows:
            for cell in row.cells:
                paras.extend(cell.paragraphs)
                if cell.tables:
                    paras.extend(_collect_table_paragraphs(cell.tables))
    return paras


def attach_unanchored_docx_comments(doc, comment_ctx: dict):
    """Close open comment ranges and anchor unanchored comments to matching paragraphs."""
    if not comment_ctx:
        return
    table_paras = _collect_table_paragraphs(getattr(doc, 'tables', ()))
    doc_paras = list(getattr(doc, 'paragraphs', ()))

    if comment_ctx.get('started'):
        if doc_paras:
            last_p = doc_paras[-1]
        elif table_paras:
            last_p = table_paras[-1]
        else:
            last_p = doc.add_paragraph('')
            doc_paras.append(last_p)
        for tid in list(comment_ctx['started']):
            append_docx_comment_end(last_p, tid, comment_ctx)

    for tid, thread in comment_ctx.get('threads_by_id', {}).items():
        if tid in comment_ctx['anchored']:
            continue
        num_ids = comment_ctx.get('id_map', {}).get(tid)
        if not num_ids:
            continue

        candidates = (
            table_paras + doc_paras
            if thread.get('in_table')
            else doc_paras + table_paras
        )
        norm_quote = re.sub(r'\s+', ' ', str(thread.get('quote') or '')).strip().lower()
        target_p = None
        if norm_quote:
            for p in candidates:
                p_norm = re.sub(r'\s+', ' ', p.text or '').strip().lower()
                if norm_quote in p_norm:
                    target_p = p
                    break
        if target_p is None:
            if doc_paras:
                target_p = doc_paras[0]
            elif candidates:
                target_p = candidates[0]
            else:
                target_p = doc.add_paragraph('')
                doc_paras.append(target_p)

        _insert_comment_starts_into_p(target_p._p, num_ids)
        _append_comment_ends_to_p(target_p._p, num_ids)
        comment_ctx['anchored'].add(tid)


def _build_comments_xml(records: List[dict]) -> bytes:
    """Serialize ``word/comments.xml`` bytes from comment records."""
    root = etree.Element(
        f'{{{W_NS}}}comments',
        nsmap={'w': W_NS, 'w14': W14_NS, 'mc': MC_NS},
    )
    root.set(f'{{{MC_NS}}}Ignorable', 'w14')

    for rec in records:
        c_el = etree.SubElement(root, f'{{{W_NS}}}comment')
        c_el.set(f'{{{W_NS}}}id', rec['num_id'])
        c_el.set(f'{{{W_NS}}}author', rec['author'])
        if rec.get('date'):
            c_el.set(f'{{{W_NS}}}date', rec['date'])
        c_el.set(f'{{{W_NS}}}initials', rec['initials'])

        lines = (rec.get('text') or '').split('\n')
        for idx, line_text in enumerate(lines):
            p_el = etree.SubElement(c_el, f'{{{W_NS}}}p')
            if idx == len(lines) - 1:
                p_el.set(f'{{{W14_NS}}}paraId', rec['para_id'])
                p_el.set(f'{{{W14_NS}}}textId', '77777777')
            r_el = etree.SubElement(p_el, f'{{{W_NS}}}r')
            t_el = etree.SubElement(r_el, f'{{{W_NS}}}t')
            if line_text != line_text.strip():
                t_el.set(f'{{{XML_NS}}}space', 'preserve')
            t_el.text = line_text

    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def _build_comments_extended_xml(records: List[dict]) -> bytes:
    """Serialize ``word/commentsExtended.xml`` bytes from comment records."""
    root = etree.Element(
        f'{{{W15_NS}}}commentsEx',
        nsmap={'w15': W15_NS, 'mc': MC_NS},
    )
    root.set(f'{{{MC_NS}}}Ignorable', 'w15')

    for rec in records:
        ex_el = etree.SubElement(root, f'{{{W15_NS}}}commentEx')
        ex_el.set(f'{{{W15_NS}}}paraId', rec['para_id'])
        if rec.get('parent_para_id'):
            ex_el.set(f'{{{W15_NS}}}paraIdParent', rec['parent_para_id'])
        ex_el.set(f'{{{W15_NS}}}done', rec.get('done', '0'))

    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def _update_content_types_xml(raw_bytes: bytes) -> bytes:
    """Ensure ``[Content_Types].xml`` includes comment XML part overrides."""
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    root = etree.fromstring(raw_bytes, parser)
    overrides = {
        el.get('PartName'): el
        for el in root.findall(f'{{{CT_NS}}}Override')
        if el.get('PartName')
    }
    for part_name, ctype in (
        ('/word/comments.xml', _COMMENTS_CT),
        ('/word/commentsExtended.xml', _COMMENTS_EXT_CT),
    ):
        el = overrides.get(part_name)
        if el is None:
            el = etree.SubElement(root, f'{{{CT_NS}}}Override')
            el.set('PartName', part_name)
        el.set('ContentType', ctype)
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def _update_document_rels_xml(raw_bytes: Optional[bytes]) -> bytes:
    """Ensure ``word/_rels/document.xml.rels`` includes comment relationships."""
    if raw_bytes:
        parser = etree.XMLParser(resolve_entities=False, no_network=True)
        root = etree.fromstring(raw_bytes, parser)
    else:
        root = etree.Element('Relationships', nsmap={None: REL_NS})

    existing_ids = set()
    by_type: Dict[str, etree._Element] = {}
    for el in root.findall(f'{{{REL_NS}}}Relationship'):
        rid = el.get('Id')
        if rid:
            existing_ids.add(rid)
        rtype = el.get('Type')
        if rtype:
            by_type[rtype] = el

    def _next_rid() -> str:
        n = 1
        while f'rId{n}' in existing_ids:
            n += 1
        rid = f'rId{n}'
        existing_ids.add(rid)
        return rid

    for rtype, target in (
        (_COMMENTS_REL, 'comments.xml'),
        (_COMMENTS_EXT_REL, 'commentsExtended.xml'),
    ):
        if rtype not in by_type:
            el = etree.SubElement(root, f'{{{REL_NS}}}Relationship')
            el.set('Id', _next_rid())
            el.set('Type', rtype)
            el.set('Target', target)

    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def inject_docx_comments_parts(docx_path: str, records: List[dict]):
    """Inject ``comments.xml`` and ``commentsExtended.xml`` into an existing ``.docx``."""
    if not records:
        return

    comments_xml = _build_comments_xml(records)
    comments_ext_xml = _build_comments_extended_xml(records)

    abs_path = os.path.abspath(docx_path)
    out_dir = os.path.dirname(abs_path) or '.'
    fd, tmp_path = tempfile.mkstemp(prefix='docx_cmt_', suffix='.docx', dir=out_dir)
    os.close(fd)

    skip_parts = {
        'word/comments.xml',
        'word/commentsExtended.xml',
        '[Content_Types].xml',
        'word/_rels/document.xml.rels',
    }
    try:
        with zipfile.ZipFile(abs_path, 'r') as zin, zipfile.ZipFile(
            tmp_path, 'w', compression=zipfile.ZIP_DEFLATED
        ) as zout:
            names = set(zin.namelist())
            for info in zin.infolist():
                if info.filename in skip_parts:
                    continue
                zout.writestr(info, zin.read(info.filename))

            ct_bytes = _update_content_types_xml(zin.read('[Content_Types].xml'))
            rels_raw = (
                zin.read('word/_rels/document.xml.rels')
                if 'word/_rels/document.xml.rels' in names
                else None
            )
            rels_bytes = _update_document_rels_xml(rels_raw)

            zout.writestr('[Content_Types].xml', ct_bytes)
            zout.writestr('word/_rels/document.xml.rels', rels_bytes)
            zout.writestr('word/comments.xml', comments_xml)
            zout.writestr('word/commentsExtended.xml', comments_ext_xml)

        os.replace(tmp_path, abs_path)
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
        raise


# ---------------------------------------------------------------------------
# Themed Tkinter Sidebar Widget
# ---------------------------------------------------------------------------

def _is_dark_color(hex_color: str) -> bool:
    """Return True if a ``#rrggbb`` color has dark relative luminance."""
    val = (hex_color or '').lstrip('#')
    if len(val) != 6:
        return False
    try:
        r, g, b = int(val[0:2], 16), int(val[2:4], 16), int(val[4:6], 16)
    except ValueError:
        return False
    return (0.299 * r + 0.587 * g + 0.114 * b) < 128


def _mix_hex(hex_a: str, hex_b: str, t: float) -> str:
    """Blend two ``#rrggbb`` hex colors with weight ``t`` toward ``hex_b``."""
    a, b = (hex_a or '').lstrip('#'), (hex_b or '').lstrip('#')
    if len(a) != 6 or len(b) != 6:
        return hex_a or '#ffffff'
    try:
        ra, ga, ba = int(a[0:2], 16), int(a[2:4], 16), int(a[4:6], 16)
        rb, gb, bb = int(b[0:2], 16), int(b[2:4], 16), int(b[4:6], 16)
    except ValueError:
        return hex_a
    r = max(0, min(255, int(ra + (rb - ra) * t)))
    g = max(0, min(255, int(ga + (gb - ga) * t)))
    bl = max(0, min(255, int(ba + (bb - ba) * t)))
    return f"#{r:02x}{g:02x}{bl:02x}"


def _format_short_date(raw_date: str) -> str:
    """Format ISO-8601 date strings as ``YYYY-MM-DD HH:MM`` with raw fallback."""
    text = (raw_date or '').strip()
    if not text:
        return ''
    m = re.match(r'^(\d{4}-\d{2}-\d{2})[T ](\d{2}:\d{2})', text)
    if m:
        return f"{m.group(1)} {m.group(2)}"
    return text


class CommentsPanel(_TK_FRAME_BASE):
    """Themed sidebar panel displaying threaded document comments and replies."""

    def __init__(
        self,
        parent,
        on_jump_to_comment: Optional[Callable[[dict], None]] = None,
        on_add_comment: Optional[Callable[[], None]] = None,
        on_reply_comment: Optional[Callable[[str, str], None]] = None,
        on_toggle_resolve: Optional[Callable[[str], None]] = None,
        on_delete_thread: Optional[Callable[[str], None]] = None,
        on_delete_reply: Optional[Callable[[str, str], None]] = None,
        get_author_name: Optional[Callable[[], str]] = None,
        set_author_name: Optional[Callable[[str], None]] = None,
        width: int = 285,
    ):
        super().__init__(parent, width=width)
        self._on_jump = on_jump_to_comment
        self._on_add = on_add_comment
        self._on_reply = on_reply_comment
        self._on_toggle_resolve = on_toggle_resolve
        self._on_delete_thread = on_delete_thread
        self._on_delete_reply = on_delete_reply
        self._get_author = get_author_name
        self._set_author = set_author_name
        self._panel_width = width

        self._theme: dict = {}
        self._palette: dict = {}
        self._threads: List[dict] = []
        self._filter_mode: str = 'all'
        self._highlighted_id: Optional[str] = None
        self._reply_open_tid: Optional[str] = None
        self._update_job: Optional[str] = None
        self._wheel_bound: bool = False

        self._card_widgets: Dict[str, tk.Frame] = {}
        self._wrap_labels: List[Tuple[tk.Label, int]] = []

        self._build_ui()
        self.apply_theme({})

    def _resolve_author(self) -> str:
        if self._get_author:
            try:
                val = (self._get_author() or '').strip()
                if val:
                    return val
            except Exception:
                pass
        try:
            return getpass.getuser() or 'Reviewer'
        except Exception:
            return 'Reviewer'

    def _build_ui(self):
        self._root_frame = tk.Frame(self, bd=0, highlightthickness=0)
        self._root_frame.pack(fill=tk.BOTH, expand=True)

        # Header bar
        self._header_frame = tk.Frame(self._root_frame, padx=8, pady=6)
        self._header_frame.pack(fill=tk.X)

        top_row = tk.Frame(self._header_frame)
        top_row.pack(fill=tk.X)
        self._top_row = top_row

        self._title_lbl = tk.Label(
            top_row, text="Comments (0)", font=("Segoe UI", 10, "bold"), anchor='w'
        )
        self._title_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self._add_btn = tk.Button(
            top_row,
            text="+ Add",
            font=("Segoe UI", 8, "bold"),
            relief=tk.FLAT,
            bd=0,
            padx=8,
            pady=2,
            cursor="hand2",
            command=self._handle_add_click,
        )
        self._add_btn.pack(side=tk.RIGHT)

        author_row = tk.Frame(self._header_frame, pady=2)
        author_row.pack(fill=tk.X)
        self._author_row = author_row

        self._author_btn = tk.Button(
            author_row,
            text=f"Author: {self._resolve_author()}",
            font=("Segoe UI", 8),
            relief=tk.FLAT,
            bd=0,
            padx=2,
            pady=1,
            anchor='w',
            cursor="hand2",
            command=self._handle_author_click,
        )
        self._author_btn.pack(side=tk.LEFT, fill=tk.X)

        # Filter bar
        self._filter_frame = tk.Frame(self._root_frame, padx=8, pady=4)
        self._filter_frame.pack(fill=tk.X)

        self._filter_btns: Dict[str, tk.Button] = {}
        for mode, label in (('all', 'All (0)'), ('open', 'Open (0)'), ('resolved', 'Resolved (0)')):
            btn = tk.Button(
                self._filter_frame,
                text=label,
                font=("Segoe UI", 8),
                relief=tk.FLAT,
                bd=0,
                padx=7,
                pady=2,
                cursor="hand2",
                command=lambda m=mode: self._set_filter(m),
            )
            btn.pack(side=tk.LEFT, padx=(0, 4))
            self._filter_btns[mode] = btn

        self._sep = tk.Frame(self._root_frame, height=1)
        self._sep.pack(fill=tk.X)

        # Scrollable cards canvas
        body_wrap = tk.Frame(self._root_frame)
        body_wrap.pack(fill=tk.BOTH, expand=True)
        self._body_wrap = body_wrap

        self._canvas = tk.Canvas(
            body_wrap,
            width=max(180, self._panel_width - 18),
            highlightthickness=0,
            bd=0,
        )
        self._scrollbar = ttk.Scrollbar(
            body_wrap, orient=tk.VERTICAL, command=self._canvas.yview
        )
        self._canvas.configure(yscrollcommand=self._scrollbar.set)
        self._scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self._canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self._cards_frame = tk.Frame(self._canvas, bd=0, highlightthickness=0)
        self._cards_window = self._canvas.create_window(
            (0, 0), window=self._cards_frame, anchor='nw'
        )

        self._cards_frame.bind('<Configure>', self._on_cards_configure)
        self._canvas.bind('<Configure>', self._on_canvas_configure)

        self.bind('<Enter>', self._bind_mousewheel, add=True)
        self.bind('<Leave>', self._unbind_mousewheel, add=True)

    def _compute_palette(self, theme: dict) -> dict:
        bg = theme.get('visual_bg', '#ffffff')
        fg = theme.get('visual_fg', '#1a1a1a')
        accent = theme.get('accent_purple', '#5b21b6')
        dark = _is_dark_color(bg)
        if dark:
            return {
                'dark': True,
                'panel_bg': bg,
                'header_bg': _mix_hex(bg, '#ffffff', 0.04),
                'card_bg': _mix_hex(bg, '#ffffff', 0.08),
                'card_resolved_bg': _mix_hex(bg, '#ffffff', 0.03),
                'fg': fg,
                'muted_fg': _mix_hex(fg, bg, 0.42),
                'border': _mix_hex(bg, '#ffffff', 0.18),
                'accent': _mix_hex(accent, '#ffffff', 0.35),
                'quote_bg': _mix_hex(bg, '#eab308', 0.18),
                'quote_fg': '#fde68a',
                'btn_bg': _mix_hex(bg, '#ffffff', 0.12),
                'btn_fg': fg,
                'active_filter_bg': _mix_hex(accent, '#ffffff', 0.25),
                'active_filter_fg': '#ffffff',
                'badge_bg': '#14532d',
                'badge_fg': '#86efac',
                'reply_bar': _mix_hex(accent, '#ffffff', 0.35),
                'entry_bg': _mix_hex(bg, '#000000', 0.25),
                'danger_fg': '#fca5a5',
            }
        return {
            'dark': False,
            'panel_bg': _mix_hex(bg, '#f3f4f6', 0.45),
            'header_bg': _mix_hex(bg, '#f3effa', 0.55),
            'card_bg': bg,
            'card_resolved_bg': _mix_hex(bg, '#f3f4f6', 0.65),
            'fg': fg,
            'muted_fg': '#6b7280',
            'border': '#d9d9e3',
            'accent': accent,
            'quote_bg': '#fef3c7',
            'quote_fg': '#78350f',
            'btn_bg': '#ede9fe',
            'btn_fg': '#3b0764',
            'active_filter_bg': accent,
            'active_filter_fg': '#ffffff',
            'badge_bg': '#dcfce7',
            'badge_fg': '#166534',
            'reply_bar': accent,
            'entry_bg': '#ffffff',
            'danger_fg': '#b91c1c',
        }

    def apply_theme(self, theme: dict):
        """Apply light/dark visual theme colors to the panel and cards."""
        self._theme = dict(theme or {})
        pal = self._compute_palette(self._theme)
        self._palette = pal

        for w in (self._root_frame, self._body_wrap, self._canvas, self._cards_frame):
            w.configure(bg=pal['panel_bg'])
        for w in (self._header_frame, self._top_row, self._author_row, self._filter_frame):
            w.configure(bg=pal['header_bg'])

        self._sep.configure(bg=pal['border'])
        self._title_lbl.configure(bg=pal['header_bg'], fg=pal['fg'])
        self._add_btn.configure(
            bg=pal['accent'], fg='#ffffff',
            activebackground=pal['btn_bg'], activeforeground=pal['fg'],
        )
        self._author_btn.configure(
            bg=pal['header_bg'], fg=pal['muted_fg'],
            activebackground=pal['header_bg'], activeforeground=pal['fg'],
        )
        self._refresh_filter_buttons()
        self._render_cards()

    def _on_cards_configure(self, _event=None):
        try:
            self._canvas.configure(scrollregion=self._canvas.bbox('all'))
        except tk.TclError:
            pass

    def _on_canvas_configure(self, event):
        try:
            self._canvas.itemconfigure(self._cards_window, width=event.width)
        except tk.TclError:
            pass
        self._update_wraplengths(event.width)

    def _update_wraplengths(self, canvas_width: int):
        for lbl, indent in self._wrap_labels:
            if lbl.winfo_exists():
                lbl.configure(wraplength=max(110, canvas_width - indent))

    def _bind_mousewheel(self, _event=None):
        if self._wheel_bound:
            return
        self._wheel_bound = True
        self._canvas.bind_all('<MouseWheel>', self._on_mousewheel)
        self._canvas.bind_all('<Button-4>', self._on_mousewheel)
        self._canvas.bind_all('<Button-5>', self._on_mousewheel)

    def _unbind_mousewheel(self, event=None):
        if not self._wheel_bound:
            return
        if event is not None:
            try:
                x, y = self.winfo_pointerxy()
                widget = self.winfo_containing(x, y)
                if widget is not None and str(widget).startswith(str(self)):
                    return
            except tk.TclError:
                pass
        self._wheel_bound = False
        try:
            self._canvas.unbind_all('<MouseWheel>')
            self._canvas.unbind_all('<Button-4>')
            self._canvas.unbind_all('<Button-5>')
        except tk.TclError:
            pass

    def _on_mousewheel(self, event):
        if not self.winfo_exists():
            return
        if getattr(event, 'num', None) == 4:
            self._canvas.yview_scroll(-1, 'units')
        elif getattr(event, 'num', None) == 5:
            self._canvas.yview_scroll(1, 'units')
        elif getattr(event, 'delta', 0):
            step = -1 if event.delta > 0 else 1
            self._canvas.yview_scroll(step, 'units')

    def _handle_add_click(self):
        if self._on_add:
            self._on_add()

    def _handle_author_click(self):
        current = self._resolve_author()
        new_name = simpledialog.askstring(
            "Comment Author",
            "Author name for new comments:",
            initialvalue=current,
            parent=self,
        )
        if new_name is not None and new_name.strip():
            cleaned = new_name.strip()
            if self._set_author:
                self._set_author(cleaned)
            self._author_btn.configure(text=f"Author: {cleaned}")

    def _set_filter(self, mode: str):
        if mode != self._filter_mode:
            self._filter_mode = mode
            self._refresh_filter_buttons()
            self._render_cards()

    def _refresh_filter_buttons(self):
        pal = self._palette
        if not pal:
            return
        total = len(self._threads)
        resolved_cnt = sum(1 for t in self._threads if t.get('resolved'))
        open_cnt = total - resolved_cnt
        labels = {
            'all': f"All ({total})",
            'open': f"Open ({open_cnt})",
            'resolved': f"Resolved ({resolved_cnt})",
        }
        self._title_lbl.configure(text=f"Comments ({total})")
        self._author_btn.configure(text=f"Author: {self._resolve_author()}")
        for mode, btn in self._filter_btns.items():
            active = (mode == self._filter_mode)
            btn.configure(
                text=labels[mode],
                bg=pal['active_filter_bg'] if active else pal['btn_bg'],
                fg=pal['active_filter_fg'] if active else pal['fg'],
                activebackground=pal['active_filter_bg'],
                activeforeground=pal['active_filter_fg'],
            )

    def update(self, md_content: str, theme: Optional[dict] = None):
        """Parse ``md_content`` comments and refresh the sidebar cards."""
        if not self.winfo_exists():
            return
        self._threads = parse_document_comments(md_content or '')
        if self._reply_open_tid and not any(
            t.get('id') == self._reply_open_tid for t in self._threads
        ):
            self._reply_open_tid = None
        if theme is not None:
            self.apply_theme(theme)
        else:
            self._refresh_filter_buttons()
            self._render_cards()

    def schedule_update(self, md_content: str, theme: Optional[dict] = None):
        """Debounce comment parsing and UI updates after document edits."""
        if self._update_job is not None:
            try:
                self.after_cancel(self._update_job)
            except tk.TclError:
                pass
            self._update_job = None
        if not self.winfo_exists():
            return
        self._update_job = self.after(
            180, lambda: self._run_scheduled_update(md_content, theme)
        )

    def _run_scheduled_update(self, md_content: str, theme: Optional[dict]):
        self._update_job = None
        if self.winfo_exists():
            self.update(md_content, theme=theme)

    def highlight_thread(self, thread_id: str):
        """Highlight the specified thread card and scroll it into view."""
        self._highlighted_id = thread_id
        target = next((t for t in self._threads if t.get('id') == thread_id), None)
        if target is not None:
            is_res = bool(target.get('resolved'))
            if (self._filter_mode == 'open' and is_res) or (
                self._filter_mode == 'resolved' and not is_res
            ):
                self._filter_mode = 'all'
                self._refresh_filter_buttons()
        self._render_cards()
        card = self._card_widgets.get(thread_id)
        if card is not None and card.winfo_exists():
            try:
                self._cards_frame.update_idletasks()
                total_h = max(1, self._cards_frame.winfo_height())
                self._canvas.yview_moveto(max(0.0, (card.winfo_y() - 6) / total_h))
            except tk.TclError:
                pass

    def _visible_threads(self) -> List[dict]:
        if self._filter_mode == 'open':
            return [t for t in self._threads if not t.get('resolved')]
        if self._filter_mode == 'resolved':
            return [t for t in self._threads if t.get('resolved')]
        return list(self._threads)

    def _render_cards(self):
        pal = self._palette
        if not pal or not self.winfo_exists():
            return

        for child in self._cards_frame.winfo_children():
            child.destroy()
        self._card_widgets.clear()
        self._wrap_labels.clear()

        visible = self._visible_threads()
        cw = max(200, self._canvas.winfo_width() or self._panel_width)

        if not visible:
            empty_msg = (
                "No comments yet.\nClick '+ Add' to comment on selected text."
                if not self._threads
                else f"No {self._filter_mode} comments."
            )
            empty_lbl = tk.Label(
                self._cards_frame,
                text=empty_msg,
                bg=pal['panel_bg'],
                fg=pal['muted_fg'],
                font=("Segoe UI", 9),
                justify=tk.CENTER,
                pady=24,
                wraplength=max(140, cw - 32),
            )
            empty_lbl.pack(fill=tk.X, padx=10)
            self._wrap_labels.append((empty_lbl, 32))
            self._on_cards_configure()
            return

        for thread in visible:
            self._build_thread_card(thread, cw)
        self._on_cards_configure()

    def _build_thread_card(self, thread: dict, canvas_width: int):
        pal = self._palette
        tid = str(thread.get('id') or '')
        resolved = bool(thread.get('resolved'))
        highlighted = (tid == self._highlighted_id)

        card_bg = pal['card_resolved_bg'] if resolved else pal['card_bg']
        border_col = pal['accent'] if highlighted else pal['border']
        border_thick = 2 if highlighted else 1

        card = tk.Frame(
            self._cards_frame,
            bg=card_bg,
            highlightbackground=border_col,
            highlightcolor=border_col,
            highlightthickness=border_thick,
            padx=8,
            pady=7,
        )
        card.pack(fill=tk.X, padx=8, pady=(6, 2))
        self._card_widgets[tid] = card

        # Clickable quote preview pill
        raw_quote = (thread.get('quote') or '').strip()
        quote_preview = (
            f'"{raw_quote[:88]}..."' if len(raw_quote) > 88 else f'"{raw_quote}"'
        ) if raw_quote else "(Unanchored comment)"

        quote_lbl = tk.Label(
            card,
            text=quote_preview,
            bg=pal['quote_bg'],
            fg=pal['quote_fg'],
            font=("Segoe UI", 8, "italic"),
            anchor='w',
            justify=tk.LEFT,
            padx=6,
            pady=3,
            cursor="hand2",
            wraplength=max(120, canvas_width - 46),
        )
        quote_lbl.pack(fill=tk.X, pady=(0, 5))
        self._wrap_labels.append((quote_lbl, 46))
        if self._on_jump:
            quote_lbl.bind('<Button-1>', lambda _e, t=thread: self._on_jump(t))

        # Root metadata row
        meta_row = tk.Frame(card, bg=card_bg)
        meta_row.pack(fill=tk.X)

        author_lbl = tk.Label(
            meta_row,
            text=thread.get('author') or 'Reviewer',
            bg=card_bg,
            fg=pal['fg'],
            font=("Segoe UI", 9, "bold"),
            anchor='w',
        )
        author_lbl.pack(side=tk.LEFT)

        if resolved:
            badge = tk.Label(
                meta_row,
                text="Resolved",
                bg=pal['badge_bg'],
                fg=pal['badge_fg'],
                font=("Segoe UI", 7, "bold"),
                padx=5,
                pady=1,
            )
            badge.pack(side=tk.RIGHT, padx=(4, 0))

        short_dt = _format_short_date(thread.get('date') or '')
        if short_dt:
            date_lbl = tk.Label(
                meta_row,
                text=short_dt,
                bg=card_bg,
                fg=pal['muted_fg'],
                font=("Segoe UI", 7),
                anchor='e',
            )
            date_lbl.pack(side=tk.RIGHT)

        # Comment body
        body_lbl = tk.Label(
            card,
            text=thread.get('text') or '',
            bg=card_bg,
            fg=pal['fg'],
            font=("Segoe UI", 9),
            anchor='w',
            justify=tk.LEFT,
            wraplength=max(120, canvas_width - 40),
        )
        body_lbl.pack(fill=tk.X, pady=(3, 4))
        self._wrap_labels.append((body_lbl, 40))

        # Replies
        replies = thread.get('replies') or []
        if replies:
            replies_wrap = tk.Frame(card, bg=card_bg)
            replies_wrap.pack(fill=tk.X, pady=(2, 4))
            for reply in replies:
                self._build_reply_row(replies_wrap, tid, reply, card_bg, canvas_width)

        # Action bar
        act_row = tk.Frame(card, bg=card_bg)
        act_row.pack(fill=tk.X, pady=(2, 0))

        def _mk_action(label: str, fg_col: str, cmd):
            btn = tk.Button(
                act_row,
                text=label,
                bg=pal['btn_bg'],
                fg=fg_col,
                activebackground=pal['border'],
                activeforeground=fg_col,
                font=("Segoe UI", 8),
                relief=tk.FLAT,
                bd=0,
                padx=6,
                pady=1,
                cursor="hand2",
                command=cmd,
            )
            btn.pack(side=tk.LEFT, padx=(0, 4))
            return btn

        _mk_action("Reply", pal['fg'], lambda t=tid: self._toggle_reply_box(t))
        _mk_action(
            "Reopen" if resolved else "Resolve",
            pal['accent'],
            lambda t=tid: self._on_toggle_resolve and self._on_toggle_resolve(t),
        )
        _mk_action(
            "Delete",
            pal['danger_fg'],
            lambda t=tid: self._on_delete_thread and self._on_delete_thread(t),
        )

        # Inline reply input row
        if self._reply_open_tid == tid:
            self._build_inline_reply_row(card, tid, card_bg)

    def _build_reply_row(
        self,
        parent: "tk.Frame",
        tid: str,
        reply: dict,
        card_bg: str,
        canvas_width: int,
    ):
        pal = self._palette
        rid = str(reply.get('id') or '')

        outer = tk.Frame(parent, bg=card_bg)
        outer.pack(fill=tk.X, pady=(2, 2))

        strip = tk.Frame(outer, bg=pal['reply_bar'], width=2)
        strip.pack(side=tk.LEFT, fill=tk.Y, padx=(4, 6))

        inner = tk.Frame(outer, bg=card_bg)
        inner.pack(side=tk.LEFT, fill=tk.X, expand=True)

        hdr = tk.Frame(inner, bg=card_bg)
        hdr.pack(fill=tk.X)

        tk.Label(
            hdr,
            text=reply.get('author') or 'Reviewer',
            bg=card_bg,
            fg=pal['fg'],
            font=("Segoe UI", 8, "bold"),
            anchor='w',
        ).pack(side=tk.LEFT)

        del_btn = tk.Button(
            hdr,
            text="×",
            bg=card_bg,
            fg=pal['muted_fg'],
            activebackground=card_bg,
            activeforeground=pal['danger_fg'],
            font=("Segoe UI", 9, "bold"),
            relief=tk.FLAT,
            bd=0,
            padx=3,
            pady=0,
            cursor="hand2",
            command=lambda t=tid, r=rid: self._on_delete_reply and self._on_delete_reply(t, r),
        )
        del_btn.pack(side=tk.RIGHT)

        r_dt = _format_short_date(reply.get('date') or '')
        if r_dt:
            tk.Label(
                hdr,
                text=r_dt,
                bg=card_bg,
                fg=pal['muted_fg'],
                font=("Segoe UI", 7),
            ).pack(side=tk.RIGHT, padx=(0, 4))

        r_body = tk.Label(
            inner,
            text=reply.get('text') or '',
            bg=card_bg,
            fg=pal['fg'],
            font=("Segoe UI", 8),
            anchor='w',
            justify=tk.LEFT,
            wraplength=max(100, canvas_width - 66),
        )
        r_body.pack(fill=tk.X)
        self._wrap_labels.append((r_body, 66))

    def _toggle_reply_box(self, tid: str):
        self._reply_open_tid = None if self._reply_open_tid == tid else tid
        self._render_cards()

    def _build_inline_reply_row(self, card: "tk.Frame", tid: str, card_bg: str):
        pal = self._palette
        row = tk.Frame(card, bg=card_bg, pady=4)
        row.pack(fill=tk.X, pady=(4, 0))

        entry = tk.Entry(
            row,
            bg=pal['entry_bg'],
            fg=pal['fg'],
            insertbackground=pal['fg'],
            relief=tk.SOLID,
            bd=1,
            font=("Segoe UI", 8),
        )
        entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 4))

        def _submit(_event=None):
            text = entry.get().strip()
            if not text:
                return
            self._reply_open_tid = None
            if self._on_reply:
                self._on_reply(tid, text)

        def _cancel(_event=None):
            self._reply_open_tid = None
            self._render_cards()

        entry.bind('<Return>', _submit)
        entry.bind('<Escape>', _cancel)

        tk.Button(
            row,
            text="Post",
            bg=pal['accent'],
            fg='#ffffff',
            font=("Segoe UI", 8, "bold"),
            relief=tk.FLAT,
            bd=0,
            padx=6,
            pady=1,
            cursor="hand2",
            command=_submit,
        ).pack(side=tk.LEFT, padx=(0, 2))

        tk.Button(
            row,
            text="Cancel",
            bg=pal['btn_bg'],
            fg=pal['fg'],
            font=("Segoe UI", 8),
            relief=tk.FLAT,
            bd=0,
            padx=5,
            pady=1,
            cursor="hand2",
            command=_cancel,
        ).pack(side=tk.LEFT)

        entry.focus_set()
