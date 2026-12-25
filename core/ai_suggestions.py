"""Headless AI rewrite extraction and word-level / AST track-change generation."""

import copy
import json
from datetime import datetime, timezone
import difflib
import re
from typing import Any, Dict, List, Optional, Tuple


_FENCE_OPEN_RE = re.compile(r'^[ \t]*(`{3,}|~{3,})([^\n]*)$')
_TOKEN_RE = re.compile(r'\S+|\s+')
_REWRITE_FENCE_LABELS = {'markdown', 'md', 'text', 'txt', 'rewrite', 'document', 'prose'}


def _find_fenced_blocks(lines: List[str]) -> List[Tuple[int, int, str, str]]:
    """Return list of (start_idx, end_idx, info_string, inner_body) for top-level fenced blocks."""
    blocks: List[Tuple[int, int, str, str]] = []
    i = 0
    n = len(lines)
    while i < n:
        m = _FENCE_OPEN_RE.match(lines[i])
        if m:
            fence = m.group(1)
            fence_char = fence[0]
            fence_len = len(fence)
            info = (m.group(2) or '').strip().lower()
            if fence_char == '`' and '`' in info:
                i += 1
                continue
            close_re = re.compile(rf'^[ \t]*{re.escape(fence_char)}{{{fence_len},}}[ \t]*$')
            track_nested = info in _REWRITE_FENCE_LABELS
            nested_stack: List[Tuple[re.Pattern, str]] = []
            start = i
            i += 1
            body_lines: List[str] = []
            closed = False
            while i < n:
                line = lines[i]
                if nested_stack:
                    if nested_stack[-1][0].match(line):
                        nested_stack.pop()
                        body_lines.append(line)
                        i += 1
                        continue
                else:
                    if close_re.match(line):
                        closed = True
                        break
                if track_nested and (not nested_stack or nested_stack[-1][1] in _REWRITE_FENCE_LABELS):
                    inner_m = _FENCE_OPEN_RE.match(line)
                    if inner_m:
                        in_fence = inner_m.group(1)
                        in_char = in_fence[0]
                        in_len = len(in_fence)
                        in_info = (inner_m.group(2) or '').strip().lower()
                        if in_info and not (in_char == '`' and '`' in in_info):
                            in_close_re = re.compile(
                                rf'^[ \t]*{re.escape(in_char)}{{{in_len},}}[ \t]*$'
                            )
                            nested_stack.append((in_close_re, in_info))
                body_lines.append(line)
                i += 1
            if closed:
                blocks.append((start, i, info, '\n'.join(body_lines)))
        i += 1
    return blocks


_VALID_COMMENT_ACTIONS = {'reply', 'resolve', 'reopen', 'edit', 'add'}


def _strip_comment_action_blocks(text: str) -> str:
    """Remove fenced ``comment-actions`` (or JSON comment-action) blocks from text."""
    lines = text.split('\n')
    blocks = _find_fenced_blocks(lines)
    if not blocks:
        return text
    remove_ranges: List[Tuple[int, int]] = []
    for start, end, info, body in blocks:
        if info in ('comment-actions', 'comment_actions', 'comments-actions'):
            remove_ranges.append((start, end))
        elif info == 'json' and _parse_comment_actions_json(body):
            remove_ranges.append((start, end))
    if not remove_ranges:
        return text
    kept: List[str] = []
    for idx, ln in enumerate(lines):
        if any(s <= idx <= e for s, e in remove_ranges):
            continue
        kept.append(ln)
    return '\n'.join(kept).strip()


def extract_ai_rewrite_text(ai_response: str) -> str:
    """Extract clean rewritten document body from an AI response.

    If the response is wrapped in a single outer fenced block (or contains a single
    clearly labeled rewrite/markdown fenced block with minimal framing prose),
    returns its inner body; otherwise returns the trimmed response.
    """
    if not ai_response:
        return ''
    text = ai_response.replace('\r\n', '\n').replace('\r', '\n').strip()
    if not text:
        return ''
    text = _strip_comment_action_blocks(text)
    if not text:
        return ''

    lines = text.split('\n')
    blocks = _find_fenced_blocks(lines)
    if len(blocks) == 1:
        start, end, info, body = blocks[0]
        outside_lines = [
            ln.strip()
            for idx, ln in enumerate(lines)
            if idx < start or idx > end
        ]
        non_empty_outside = [ln for ln in outside_lines if ln]
        # Pure single-fence wrapper or brief intro/outro around a labeled rewrite fence
        if not non_empty_outside:
            return body.strip()
        if info in _REWRITE_FENCE_LABELS and len(non_empty_outside) <= 3 and len(body.strip()) >= len(text) * 0.4:
            return body.strip()

    return text


def format_comments_for_ai(comments: List[dict], *, instructions: bool = True) -> str:
    """Format document comment threads and reply chains into an AI-readable summary."""
    threads = [c for c in (comments or []) if isinstance(c, dict) and str(c.get('id') or '').strip()]
    if not threads:
        return ''

    lines: List[str] = [
        '[Document Comments & Reply Threads]',
        (
            'Note: Inline markers `<!-- c:ID -->...<!-- /c:ID -->` in the document indicate anchored text. '
            'If asked to reply to, resolve, reopen, edit, or add comments, include a fenced ```comment-actions '
            'JSON array with items such as '
            '{"action": "reply", "comment_id": "c1", "text": "..."}, '
            '{"action": "resolve", "comment_id": "c1", "resolved": true}, '
            '{"action": "edit", "comment_id": "c1", "text": "..."}, or '
            '{"action": "add", "quote": "exact text", "text": "..."}.'
        ),
    ]
    if not instructions:
        lines.pop()
    for c in threads:
        cid = str(c.get('id') or '').strip()
        status = 'Resolved' if c.get('resolved') else 'Open'
        author = str(c.get('author') or 'Reviewer').strip() or 'Reviewer'
        date_str = str(c.get('date') or '').strip()
        quote = str(c.get('quote') or '').strip()
        body = str(c.get('text') or '').strip()

        header = f'- Comment {cid} [{status}] by {author}'
        if date_str:
            header += f' ({date_str})'
        if quote:
            header += f' on "{quote}"'
        header += ':'
        lines.append(header)
        lines.append(f'  "{body}"')

        for r in (c.get('replies') or []):
            if not isinstance(r, dict):
                continue
            rid = str(r.get('id') or '').strip() or 'r?'
            r_author = str(r.get('author') or 'Reviewer').strip() or 'Reviewer'
            r_date = str(r.get('date') or '').strip()
            r_text = str(r.get('text') or '').strip()
            r_hdr = f'  - Reply {rid} by {r_author}'
            if r_date:
                r_hdr += f' ({r_date})'
            lines.append(f'{r_hdr}: "{r_text}"')

    lines.append('[End Document Comments]')
    return '\n'.join(lines)


def _normalize_comment_action(raw: Any) -> Optional[Dict[str, Any]]:
    """Normalize a raw JSON object into a canonical comment action dictionary."""
    if not isinstance(raw, dict):
        return None
    act = str(raw.get('action') or '').strip().lower()
    if act not in _VALID_COMMENT_ACTIONS:
        return None
    cid = str(raw.get('comment_id') or raw.get('id') or '').strip()
    text = str(raw.get('text') or raw.get('reply') or '').strip()
    quote = str(raw.get('quote') or '').strip()

    if act == 'reply':
        if not cid or not text:
            return None
        return {'action': 'reply', 'comment_id': cid, 'text': text}
    if act == 'resolve':
        if not cid:
            return None
        resolved = raw.get('resolved', True)
        if isinstance(resolved, str):
            resolved = resolved.strip().lower() in ('true', '1', 'yes')
        else:
            resolved = bool(resolved)
        return {'action': 'resolve', 'comment_id': cid, 'resolved': resolved}
    if act == 'reopen':
        if not cid:
            return None
        return {'action': 'resolve', 'comment_id': cid, 'resolved': False}
    if act == 'edit':
        if not cid or not text:
            return None
        return {'action': 'edit', 'comment_id': cid, 'text': text}
    if act == 'add':
        if not text:
            return None
        return {'action': 'add', 'quote': quote, 'text': text}
    return None


def _parse_comment_actions_json(raw_json: str) -> List[Dict[str, Any]]:
    """Parse JSON text (list or dict with 'actions') into validated comment action dicts."""
    s = (raw_json or '').strip()
    if not s:
        return []
    try:
        parsed = json.loads(s)
    except Exception:
        return []
    if isinstance(parsed, dict):
        if isinstance(parsed.get('actions'), list):
            items = parsed['actions']
        else:
            items = [parsed]
    elif isinstance(parsed, list):
        items = parsed
    else:
        return []

    out: List[Dict[str, Any]] = []
    for item in items:
        norm = _normalize_comment_action(item)
        if norm is not None:
            out.append(norm)
    return out


def extract_ai_comment_actions(ai_response: str) -> List[Dict[str, Any]]:
    """Extract structured comment action objects from fenced blocks in an AI response."""
    if not ai_response:
        return []
    text = ai_response.replace('\r\n', '\n').replace('\r', '\n')
    lines = text.split('\n')
    actions: List[Dict[str, Any]] = []
    for _start, _end, info, body in _find_fenced_blocks(lines):
        if info in ('comment-actions', 'comment_actions', 'comments-actions', 'json'):
            actions.extend(_parse_comment_actions_json(body))
    return actions


def compute_track_change_hunks(
    original_text: str,
    suggested_text: str,
    author: str = 'AI Assistant',
    date: Optional[str] = None,
) -> List[dict]:
    """Compute ordered word-level track-change hunks between original and suggested text."""
    orig_tokens = _TOKEN_RE.findall(original_text or '')
    new_tokens = _TOKEN_RE.findall(suggested_text or '')
    matcher = difflib.SequenceMatcher(None, orig_tokens, new_tokens, autojunk=False)

    stamp = date or datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')
    eff_author = author or 'AI Assistant'

    hunks: List[dict] = []
    change_seq = 1

    def _next_id() -> str:
        nonlocal change_seq
        cid = f'ai-{change_seq}'
        change_seq += 1
        return cid

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == 'equal':
            txt = ''.join(orig_tokens[i1:i2])
            if txt:
                hunks.append({
                    'op': 'equal',
                    'text': txt,
                    'changeId': '',
                    'author': eff_author,
                    'date': stamp,
                })
        elif tag == 'delete':
            txt = ''.join(orig_tokens[i1:i2])
            if txt:
                hunks.append({
                    'op': 'delete',
                    'text': txt,
                    'changeId': _next_id(),
                    'author': eff_author,
                    'date': stamp,
                })
        elif tag == 'insert':
            txt = ''.join(new_tokens[j1:j2])
            if txt:
                hunks.append({
                    'op': 'insert',
                    'text': txt,
                    'changeId': _next_id(),
                    'author': eff_author,
                    'date': stamp,
                })
        elif tag == 'replace':
            del_txt = ''.join(orig_tokens[i1:i2])
            ins_txt = ''.join(new_tokens[j1:j2])
            if del_txt:
                hunks.append({
                    'op': 'delete',
                    'text': del_txt,
                    'changeId': _next_id(),
                    'author': eff_author,
                    'date': stamp,
                })
            if ins_txt:
                hunks.append({
                    'op': 'insert',
                    'text': ins_txt,
                    'changeId': _next_id(),
                    'author': eff_author,
                    'date': stamp,
                })

    return hunks


# ---------------------------------------------------------------------------
# AST-level Track Changes (ProseMirror JSON <-> Markdown)
# ---------------------------------------------------------------------------

_TEXTBLOCK_TYPES = {'paragraph', 'heading', 'caption', 'codeBlock'}
_MARKABLE_TEXTBLOCK_TYPES = {'paragraph', 'heading', 'caption'}
_LIST_CONTAINER_TYPES = {'bulletList', 'orderedList', 'taskList'}
_CONTAINER_BLOCK_TYPES = {'bulletList', 'orderedList', 'taskList', 'blockquote', 'table'}


def _strip_track_marks(marks: Optional[List[dict]]) -> List[dict]:
    """Return a deep copy of ``marks`` excluding any ``insertion``/``deletion`` marks."""
    if not marks:
        return []
    out: List[dict] = []
    for m in marks:
        if isinstance(m, dict) and m.get('type') not in ('insertion', 'deletion'):
            out.append(copy.deepcopy(m))
    return out


def _make_track_mark(kind: str, change_id: str, author: str, date: str) -> dict:
    return {
        'type': kind,
        'attrs': {
            'changeId': change_id,
            'author': author,
            'date': date,
        },
    }


def _node_plain_text(node: Any) -> str:
    """Extract readable plain text from a ProseMirror node."""
    if not isinstance(node, dict):
        return ''
    ntype = node.get('type')
    if ntype == 'text':
        return str(node.get('text') or '')
    if ntype == 'hardBreak':
        return '\n'
    if ntype == 'mathInline':
        latex = str((node.get('attrs') or {}).get('latex') or '')
        return f'${latex}$' if latex else ''
    if ntype == 'mathBlock':
        return str((node.get('attrs') or {}).get('latex') or '')
    if ntype == 'crossRef':
        attrs = node.get('attrs') or {}
        return str(attrs.get('display') or attrs.get('label') or attrs.get('targetId') or attrs.get('text') or attrs.get('target') or '')
    if ntype == 'image':
        attrs = node.get('attrs') or {}
        return str(attrs.get('alt') or attrs.get('caption') or attrs.get('src') or '')

    content = node.get('content') or []
    if not content:
        return ''

    if ntype in _TEXTBLOCK_TYPES:
        return ''.join(_node_plain_text(c) for c in content)

    if ntype == 'table':
        row_texts: List[str] = []
        for row in content:
            if not isinstance(row, dict):
                continue
            cells = [_node_plain_text(cell).replace('\n', ' ').strip() for cell in (row.get('content') or [])]
            row_texts.append(' | '.join(cells))
        return '\n'.join(row_texts)

    if ntype in _LIST_CONTAINER_TYPES or ntype == 'blockquote':
        parts = [_node_plain_text(c) for c in content]
        return '\n'.join(p for p in parts if p)

    if ntype in ('listItem', 'taskItem', 'tableCell', 'tableHeader'):
        parts = [_node_plain_text(c) for c in content]
        return '\n'.join(p for p in parts if p)

    if ntype == 'tableRow':
        cells = [_node_plain_text(c).replace('\n', ' ').strip() for c in content]
        return ' | '.join(cells)

    return '\n'.join(_node_plain_text(c) for c in content if _node_plain_text(c))


def _atom_key(node: dict) -> Tuple[str, str, str]:
    ntype = str(node.get('type') or '')
    if ntype == 'hardBreak':
        return ('\x00ATOM', 'hardBreak', '')
    if ntype == 'mathInline':
        latex = str((node.get('attrs') or {}).get('latex') or '')
        return ('\x00ATOM', 'mathInline', latex)
    return ('\x00ATOM', ntype, json.dumps(node.get('attrs') or {}, sort_keys=True, ensure_ascii=False))


def _tokenize_inline(content: Optional[List[dict]]) -> List[dict]:
    """Convert inline AST nodes into word/whitespace tokens (with char-level marks) and atoms."""
    tokens: List[dict] = []
    buf_chars: List[str] = []
    buf_marks: List[List[dict]] = []

    def _flush_text() -> None:
        if not buf_chars:
            return
        full_text = ''.join(buf_chars)
        for m in _TOKEN_RE.finditer(full_text):
            s_idx, e_idx = m.start(), m.end()
            tok_str = m.group(0)
            segments: List[Tuple[str, List[dict]]] = []
            cur_chars: List[str] = [full_text[s_idx]]
            cur_marks = buf_marks[s_idx]
            for pos in range(s_idx + 1, e_idx):
                if buf_marks[pos] == cur_marks:
                    cur_chars.append(full_text[pos])
                else:
                    segments.append((''.join(cur_chars), copy.deepcopy(cur_marks)))
                    cur_chars = [full_text[pos]]
                    cur_marks = buf_marks[pos]
            segments.append((''.join(cur_chars), copy.deepcopy(cur_marks)))
            tokens.append({
                'key': tok_str,
                'kind': 'text',
                'text': tok_str,
                'segments': segments,
            })
        buf_chars.clear()
        buf_marks.clear()

    for node in content or []:
        if not isinstance(node, dict):
            continue
        if node.get('type') == 'text':
            txt = str(node.get('text') or '')
            if not txt:
                continue
            marks = [copy.deepcopy(m) for m in (node.get('marks') or []) if isinstance(m, dict)]
            for ch in txt:
                buf_chars.append(ch)
                buf_marks.append(marks)
        else:
            _flush_text()
            tokens.append({
                'key': _atom_key(node),
                'kind': 'atom',
                'node': copy.deepcopy(node),
            })

    _flush_text()
    return tokens


def _merge_inline_nodes(nodes: List[dict]) -> List[dict]:
    """Merge adjacent text nodes with identical marks and drop empty text nodes."""
    merged: List[dict] = []
    for n in nodes:
        if not isinstance(n, dict):
            continue
        if n.get('type') == 'text':
            txt = str(n.get('text') or '')
            if not txt:
                continue
            marks = [m for m in (n.get('marks') or []) if isinstance(m, dict)]
            if merged and merged[-1].get('type') == 'text' and (merged[-1].get('marks') or []) == marks:
                merged[-1]['text'] = merged[-1]['text'] + txt
            else:
                item: Dict[str, Any] = {'type': 'text', 'text': txt}
                if marks:
                    item['marks'] = marks
                merged.append(item)
        else:
            merged.append(n)
    return merged


def _get_track_mark(marks: Optional[List[dict]]) -> Optional[dict]:
    """Return the first ``insertion`` or ``deletion`` mark in ``marks``, or None."""
    for m in marks or ():
        if isinstance(m, dict) and m.get('type') in ('insertion', 'deletion'):
            return m
    return None


def _has_authored_track_marks(node: Any) -> bool:
    """Return True if ``node`` contains any ``insertion``/``deletion`` mark with non-empty author."""
    if not isinstance(node, dict):
        return False
    if node.get('type') == 'text':
        tm = _get_track_mark(node.get('marks'))
        if tm is not None:
            attrs = tm.get('attrs') or {}
            if str(attrs.get('author') or '').strip():
                return True
        return False
    return any(_has_authored_track_marks(ch) for ch in (node.get('content') or ()))


def _collect_track_signatures(node: Any) -> set:
    """Collect ``(type, changeId, author)`` tuples present on text nodes in ``node``."""
    sigs: set = set()
    if not isinstance(node, dict):
        return sigs
    if node.get('type') == 'text':
        tm = _get_track_mark(node.get('marks'))
        if tm is not None:
            attrs = tm.get('attrs') or {}
            sigs.add((
                str(tm.get('type') or ''),
                str(attrs.get('changeId') or ''),
                str(attrs.get('author') or ''),
            ))
        return sigs
    for ch in node.get('content') or ():
        sigs.update(_collect_track_signatures(ch))
    return sigs


def _node_pre_edit_plain_text(node: Any) -> str:
    """Extract plain text excluding ``insertion``-marked text (pre-edit text of a tracked node)."""
    if not isinstance(node, dict):
        return ''
    ntype = node.get('type')
    if ntype == 'text':
        tm = _get_track_mark(node.get('marks'))
        if tm is not None and tm.get('type') == 'insertion':
            return ''
        return str(node.get('text') or '')
    if ntype in ('hardBreak', 'mathInline', 'mathBlock', 'crossRef', 'image'):
        return _node_plain_text(node)
    content = node.get('content') or []
    if not content:
        return ''
    if ntype in _TEXTBLOCK_TYPES:
        return ''.join(_node_pre_edit_plain_text(c) for c in content)
    if ntype in ('tableRow',):
        return ' | '.join(_node_pre_edit_plain_text(c).replace('\n', ' ').strip() for c in content)
    return '\n'.join(_node_pre_edit_plain_text(c) for c in content if _node_pre_edit_plain_text(c))


def _count_track_mark_groups(node: Any, exclude_sigs: Optional[set] = None) -> Tuple[int, int]:
    """Count distinct ``(insertion, deletion)`` change groups inside ``node``."""
    seen_ins: set = set()
    seen_del: set = set()
    anon_ins = 0
    anon_del = 0
    last_anon: Optional[str] = None

    def _walk(cur: Any) -> None:
        nonlocal anon_ins, anon_del, last_anon
        if not isinstance(cur, dict):
            return
        if cur.get('type') == 'text':
            tm = _get_track_mark(cur.get('marks'))
            if tm is None or not str(cur.get('text') or ''):
                last_anon = None
                return
            attrs = tm.get('attrs') or {}
            kind = str(tm.get('type') or '')
            cid = str(attrs.get('changeId') or '').strip()
            author = str(attrs.get('author') or '')
            if exclude_sigs and (kind, cid, author) in exclude_sigs:
                last_anon = None
                return
            if cid:
                last_anon = None
                if kind == 'insertion':
                    seen_ins.add(cid)
                elif kind == 'deletion':
                    seen_del.add(cid)
            else:
                if last_anon != kind:
                    if kind == 'insertion':
                        anon_ins += 1
                    elif kind == 'deletion':
                        anon_del += 1
                    last_anon = kind
            return
        for ch in cur.get('content') or ():
            _walk(ch)
        last_anon = None

    _walk(node)
    return len(seen_ins) + anon_ins, len(seen_del) + anon_del


def _collect_node_hunks(node: Any, fallback_author: str = '', fallback_date: str = '') -> List[dict]:
    """Build preview hunks directly from tracked and untracked inline nodes inside ``node``."""
    hunks: List[dict] = []

    def _push(op: str, text: str, cid: str, author: str, date: str) -> None:
        if not text:
            return
        if (
            hunks
            and hunks[-1]['op'] == op
            and hunks[-1]['changeId'] == cid
            and hunks[-1]['author'] == author
        ):
            hunks[-1]['text'] += text
        else:
            hunks.append({
                'op': op,
                'text': text,
                'changeId': cid,
                'author': author,
                'date': date,
            })

    def _walk(cur: Any) -> None:
        if not isinstance(cur, dict):
            return
        ntype = cur.get('type')
        if ntype == 'text':
            txt = str(cur.get('text') or '')
            if not txt:
                return
            tm = _get_track_mark(cur.get('marks'))
            if tm is None:
                _push('equal', txt, '', fallback_author, fallback_date)
            else:
                attrs = tm.get('attrs') or {}
                op = 'insert' if tm.get('type') == 'insertion' else 'delete'
                _push(
                    op,
                    txt,
                    str(attrs.get('changeId') or ''),
                    str(attrs.get('author') or fallback_author),
                    str(attrs.get('date') or fallback_date),
                )
            return
        if ntype in ('hardBreak', 'mathInline', 'crossRef', 'image'):
            txt = _node_plain_text(cur)
            if txt:
                _push('equal', txt, '', fallback_author, fallback_date)
            return
        for ch in cur.get('content') or ():
            _walk(ch)

    _walk(node)
    return hunks


def _max_ai_change_seq(blocks: List[dict]) -> int:
    """Return the highest integer N from existing ``ai-N`` changeIds in ``blocks``."""
    best = 0
    pat = re.compile(r'^ai-(\d+)$')

    def _walk(cur: Any) -> None:
        nonlocal best
        if not isinstance(cur, dict):
            return
        if cur.get('type') == 'text':
            for m in cur.get('marks') or ():
                if isinstance(m, dict) and m.get('type') in ('insertion', 'deletion'):
                    cid = str((m.get('attrs') or {}).get('changeId') or '')
                    hit = pat.match(cid)
                    if hit:
                        best = max(best, int(hit.group(1)))
            return
        for ch in cur.get('content') or ():
            _walk(ch)

    for blk in blocks or ():
        _walk(blk)
    return best


def _add_track_mark_recursive(
    node: dict,
    kind: str,
    change_id: str,
    author: str,
    date: str,
    in_code_block: bool = False,
    preserve_existing: bool = False,
) -> bool:
    """Recursively attach ``insertion`` or ``deletion`` mark to text nodes inside ``node``.

    When ``preserve_existing`` is True, text nodes that already carry an ``insertion``
    or ``deletion`` mark retain their existing mark and original author/date/changeId.
    Returns True if at least one text node received the new mark.
    """
    if not isinstance(node, dict):
        return False
    ntype = node.get('type')
    if ntype == 'codeBlock':
        return False
    if ntype == 'text':
        if in_code_block or not str(node.get('text') or ''):
            return False
        if preserve_existing and _get_track_mark(node.get('marks')) is not None:
            return False
        base_marks = _strip_track_marks(node.get('marks'))
        base_marks.append(_make_track_mark(kind, change_id, author, date))
        node['marks'] = base_marks
        return True

    changed = False
    for child in node.get('content') or []:
        if _add_track_mark_recursive(
            child, kind, change_id, author, date,
            in_code_block=in_code_block,
            preserve_existing=preserve_existing,
        ):
            changed = True
    return changed


def _block_signature(block: dict) -> Tuple[str, str]:
    """Return ``(block_type, lowercase_plain_text)`` key for primary block alignment."""
    btype = str(block.get('type') or '')
    txt = _node_plain_text(block).strip().lower()
    if btype in ('image', 'mathBlock', 'sectionBreak'):
        txt = json.dumps(block.get('attrs') or {}, sort_keys=True, ensure_ascii=False) + '|' + txt
    return (btype, txt)


def _word_similarity(a: str, b: str) -> float:
    """Compute similarity in [0.0, 1.0] based on non-whitespace word tokens."""
    a_words = [t for t in _TOKEN_RE.findall((a or '').lower()) if not t.isspace()]
    b_words = [t for t in _TOKEN_RE.findall((b or '').lower()) if not t.isspace()]
    if not a_words and not b_words:
        return 1.0
    if not a_words or not b_words:
        return 0.0
    word_ratio = difflib.SequenceMatcher(None, a_words, b_words, autojunk=False).ratio()
    if word_ratio > 0.0:
        return word_ratio
    # Small character-level fallback only when words differ slightly (e.g., typo/punctuation)
    char_ratio = difflib.SequenceMatcher(None, (a or '').lower(), (b or '').lower(), autojunk=False).ratio()
    return char_ratio * 0.35


def _pair_score(b1: dict, b2: dict, single_pair: bool) -> Optional[float]:
    """Return compatibility score for pairing two blocks in a replace run, or None."""
    t1 = str(b1.get('type') or '')
    t2 = str(b2.get('type') or '')

    if t1 == t2:
        if t1 not in _TEXTBLOCK_TYPES and t1 not in _CONTAINER_BLOCK_TYPES and t1 not in ('listItem', 'taskItem', 'tableRow', 'tableCell', 'tableHeader'):
            return None
        sim = _word_similarity(_node_plain_text(b1), _node_plain_text(b2))
        if _has_authored_track_marks(b2):
            sim = max(sim, _word_similarity(_node_plain_text(b1), _node_pre_edit_plain_text(b2)))
        if single_pair:
            return sim + 0.05
        threshold = 0.15 if t1 in (_CONTAINER_BLOCK_TYPES | {'listItem', 'taskItem', 'tableRow'}) else 0.20
        return (sim + 0.01) if sim >= threshold else None

    # Allow caption <-> paragraph fallback when text closely matches (Markdown parses captions as paragraphs)
    if (t1 == 'caption' and t2 == 'paragraph') or (t1 == 'paragraph' and t2 == 'caption'):
        sim = _word_similarity(_node_plain_text(b1), _node_plain_text(b2))
        if _has_authored_track_marks(b2):
            sim = max(sim, _word_similarity(_node_plain_text(b1), _node_pre_edit_plain_text(b2)))
        if sim >= 0.45:
            return sim
    return None


def _align_replace_run(orig_slice: List[dict], rev_slice: List[dict]) -> List[Tuple[str, Optional[dict], Optional[dict]]]:
    """Align a SequenceMatcher ``replace`` block slice via order-preserving DP pairing."""
    m = len(orig_slice)
    n = len(rev_slice)
    if m == 0:
        return [('insert', None, b) for b in rev_slice]
    if n == 0:
        return [('delete', b, None) for b in orig_slice]

    single_pair = (m == 1 and n == 1)
    if m * n > 25000:
        # Fast linear fallback for huge unaligned runs
        out: List[Tuple[str, Optional[dict], Optional[dict]]] = []
        k = min(m, n)
        for idx in range(k):
            if _pair_score(orig_slice[idx], rev_slice[idx], single_pair=(k == 1 and m == n)) is not None:
                out.append(('match', orig_slice[idx], rev_slice[idx]))
            else:
                out.append(('delete', orig_slice[idx], None))
                out.append(('insert', None, rev_slice[idx]))
        for idx in range(k, m):
            out.append(('delete', orig_slice[idx], None))
        for idx in range(k, n):
            out.append(('insert', None, rev_slice[idx]))
        return out

    # DP table: score[i][j] = best score aligning orig_slice[i:] with rev_slice[j:]
    dp = [[0.0] * (n + 1) for _ in range(m + 1)]
    choice = [[0] * (n + 1) for _ in range(m + 1)]  # 1=match, 2=delete, 3=insert

    for i in range(m - 1, -1, -1):
        choice[i][n] = 2
    for j in range(n - 1, -1, -1):
        choice[m][j] = 3

    for i in range(m - 1, -1, -1):
        for j in range(n - 1, -1, -1):
            best_score = dp[i + 1][j]
            best_op = 2  # delete orig[i]
            if dp[i][j + 1] > best_score:
                best_score = dp[i][j + 1]
                best_op = 3  # insert rev[j]
            ps = _pair_score(orig_slice[i], rev_slice[j], single_pair=single_pair)
            if ps is not None:
                cand = ps + dp[i + 1][j + 1]
                if cand >= best_score:
                    best_score = cand
                    best_op = 1  # match
            dp[i][j] = best_score
            choice[i][j] = best_op

    aligned: List[Tuple[str, Optional[dict], Optional[dict]]] = []
    i = 0
    j = 0
    while i < m or j < n:
        op = choice[i][j]
        if op == 1 and i < m and j < n:
            aligned.append(('match', orig_slice[i], rev_slice[j]))
            i += 1
            j += 1
        elif op == 2 and i < m:
            aligned.append(('delete', orig_slice[i], None))
            i += 1
        else:
            aligned.append(('insert', None, rev_slice[j]))
            j += 1
    return aligned


def _align_block_sequences(orig_seq: List[dict], rev_seq: List[dict]) -> List[Tuple[str, Optional[dict], Optional[dict]]]:
    """Align two lists of blocks/items using SequenceMatcher + secondary replace pairing."""
    orig_keys = [_block_signature(b) for b in orig_seq]
    rev_keys = [_block_signature(b) for b in rev_seq]
    matcher = difflib.SequenceMatcher(None, orig_keys, rev_keys, autojunk=False)

    ops: List[Tuple[str, Optional[dict], Optional[dict]]] = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == 'equal':
            for oi, rj in zip(range(i1, i2), range(j1, j2)):
                ops.append(('match', orig_seq[oi], rev_seq[rj]))
        elif tag == 'delete':
            for oi in range(i1, i2):
                ops.append(('delete', orig_seq[oi], None))
        elif tag == 'insert':
            for rj in range(j1, j2):
                ops.append(('insert', None, rev_seq[rj]))
        elif tag == 'replace':
            ops.extend(_align_replace_run(orig_seq[i1:i2], rev_seq[j1:j2]))
    return ops


def compute_ast_track_changes_from_docs(
    orig_doc: dict,
    rev_doc: dict,
    author: str = 'Collaborator',
    date: Optional[str] = None,
) -> dict:
    """Compute structural AST-level track changes between two ProseMirror document ASTs.

    Preserves native Word/ProseMirror ``insertion`` and ``deletion`` marks in ``rev_doc``
    that already carry an original ``author``/``date``/``changeId``, while marking any
    untracked insertions or deletions with ``author`` and ``date``.
    """
    eff_author = author or 'Collaborator'
    stamp = date or datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')

    if isinstance(orig_doc, dict) and isinstance(orig_doc.get('doc'), dict):
        orig_node = orig_doc['doc']
    elif isinstance(orig_doc, dict):
        orig_node = orig_doc
    else:
        orig_node = {'type': 'doc', 'content': []}

    if isinstance(rev_doc, dict) and isinstance(rev_doc.get('doc'), dict):
        rev_node_doc = rev_doc['doc']
    elif isinstance(rev_doc, dict):
        rev_node_doc = rev_doc
    else:
        rev_node_doc = {'type': 'doc', 'content': []}

    orig_blocks: List[dict] = copy.deepcopy(orig_node.get('content') or [])
    rev_blocks: List[dict] = copy.deepcopy(rev_node_doc.get('content') or [])

    change_seq = max(_max_ai_change_seq(orig_blocks), _max_ai_change_seq(rev_blocks))
    insertions_count = 0
    deletions_count = 0

    def _next_id() -> str:
        nonlocal change_seq
        change_seq += 1
        return f'ai-{change_seq}'

    def _make_deleted_node(orig_node: dict) -> Tuple[dict, Optional[str]]:
        copied = copy.deepcopy(orig_node)
        cid = f'ai-{change_seq + 1}'
        if _add_track_mark_recursive(copied, 'deletion', cid, eff_author, stamp):
            nonlocal deletions_count
            _next_id()
            deletions_count += 1
            return copied, cid
        return copied, None

    def _make_inserted_node(rev_node: dict) -> Tuple[dict, Optional[str]]:
        nonlocal insertions_count, deletions_count
        copied = copy.deepcopy(rev_node)
        existing_sigs = _collect_track_signatures(copied)
        cid = f'ai-{change_seq + 1}'
        stamped_new = _add_track_mark_recursive(
            copied, 'insertion', cid, eff_author, stamp, preserve_existing=True
        )
        if stamped_new:
            _next_id()
            insertions_count += 1
        if existing_sigs:
            ex_ins, ex_del = _count_track_mark_groups(rev_node)
            insertions_count += ex_ins
            deletions_count += ex_del
        return copied, (cid if stamped_new else None)

    def _diff_markable_textblock_preserving_marks(
        orig_blk: dict,
        rev_blk: dict,
    ) -> Tuple[dict, bool, List[dict]]:
        nonlocal insertions_count, deletions_count
        orig_content = orig_blk.get('content') or []
        rev_content = rev_blk.get('content') or []
        orig_track_sigs = _collect_track_signatures(orig_blk)

        # Partition rev_content into pre-edit tokens (untracked + deletions + marks already in orig)
        # and newly introduced collaborator insertions keyed by character offset in rev_pre.
        buf_chars: List[str] = []
        buf_marks: List[List[dict]] = []
        ins_at_char: Dict[int, List[dict]] = {}
        raw_atoms: List[Tuple[int, dict]] = []

        for node in rev_content:
            if not isinstance(node, dict):
                continue
            if node.get('type') == 'text':
                txt = str(node.get('text') or '')
                if not txt:
                    continue
                marks = [copy.deepcopy(m) for m in (node.get('marks') or []) if isinstance(m, dict)]
                tm = _get_track_mark(marks)
                is_new_ins = False
                if tm is not None and tm.get('type') == 'insertion':
                    attrs = tm.get('attrs') or {}
                    sig = ('insertion', str(attrs.get('changeId') or ''), str(attrs.get('author') or ''))
                    if sig not in orig_track_sigs and (str(attrs.get('author') or '').strip() or not orig_track_sigs):
                        is_new_ins = True
                if is_new_ins:
                    ins_at_char.setdefault(len(buf_chars), []).append(copy.deepcopy(node))
                else:
                    for ch in txt:
                        buf_chars.append(ch)
                        buf_marks.append(marks)
            else:
                raw_atoms.append((len(buf_chars), copy.deepcopy(node)))

        full_text = ''.join(buf_chars)
        rev_pre_tokens: List[dict] = []
        atom_idx = 0

        def _push_atoms_at(pos: int) -> None:
            nonlocal atom_idx
            while atom_idx < len(raw_atoms) and raw_atoms[atom_idx][0] <= pos:
                apos, anode = raw_atoms[atom_idx]
                rev_pre_tokens.append({
                    'key': _atom_key(anode),
                    'kind': 'atom',
                    'node': anode,
                    'char_start': apos,
                    'char_end': apos,
                })
                atom_idx += 1

        for m in _TOKEN_RE.finditer(full_text):
            s_idx, e_idx = m.start(), m.end()
            _push_atoms_at(s_idx)
            tok_str = m.group(0)
            segments: List[Tuple[str, List[dict]]] = []
            cur_chars: List[str] = [full_text[s_idx]]
            cur_marks = buf_marks[s_idx]
            for pos in range(s_idx + 1, e_idx):
                if buf_marks[pos] == cur_marks:
                    cur_chars.append(full_text[pos])
                else:
                    segments.append((''.join(cur_chars), copy.deepcopy(cur_marks)))
                    cur_chars = [full_text[pos]]
                    cur_marks = buf_marks[pos]
            segments.append((''.join(cur_chars), copy.deepcopy(cur_marks)))
            rev_pre_tokens.append({
                'key': tok_str,
                'kind': 'text',
                'text': tok_str,
                'segments': segments,
                'char_start': s_idx,
                'char_end': e_idx,
            })
        _push_atoms_at(len(full_text))

        orig_tokens = _tokenize_inline(orig_content)
        orig_keys = [t['key'] for t in orig_tokens]
        rev_pre_keys = [t['key'] for t in rev_pre_tokens]

        matcher = difflib.SequenceMatcher(None, orig_keys, rev_pre_keys, autojunk=False)
        emitted_nodes: List[dict] = []
        hunks: List[dict] = []
        modified = False
        seen_existing_cids: set = set()
        flushed_pos = -1

        def _append_hunk(op: str, text: str, cid: str, h_author: str = eff_author, h_date: str = stamp) -> None:
            if not text:
                return
            if (
                hunks
                and hunks[-1]['op'] == op
                and hunks[-1]['changeId'] == cid
                and hunks[-1]['author'] == h_author
            ):
                hunks[-1]['text'] += text
            else:
                hunks.append({
                    'op': op,
                    'text': text,
                    'changeId': cid,
                    'author': h_author,
                    'date': h_date,
                })

        def _record_preserved_mark(tm: dict) -> None:
            nonlocal insertions_count, deletions_count, modified
            kind = str(tm.get('type') or '')
            attrs = tm.get('attrs') or {}
            cid = str(attrs.get('changeId') or '')
            t_author = str(attrs.get('author') or '')
            if (kind, cid, t_author) in orig_track_sigs:
                return
            modified = True
            key = (kind, cid, t_author) if cid else None
            if key is not None:
                if key in seen_existing_cids:
                    return
                seen_existing_cids.add(key)
            if kind == 'insertion':
                insertions_count += 1
            elif kind == 'deletion':
                deletions_count += 1

        def _flush_ins_up_to(limit_pos: int) -> None:
            nonlocal flushed_pos
            if not ins_at_char:
                return
            positions = sorted(p for p in ins_at_char if flushed_pos < p <= limit_pos)
            for pos in positions:
                for inode in ins_at_char[pos]:
                    emitted_nodes.append(copy.deepcopy(inode))
                    txt = str(inode.get('text') or '')
                    tm = _get_track_mark(inode.get('marks'))
                    if tm is not None:
                        _record_preserved_mark(tm)
                        attrs = tm.get('attrs') or {}
                        _append_hunk(
                            'insert',
                            txt,
                            str(attrs.get('changeId') or ''),
                            str(attrs.get('author') or eff_author),
                            str(attrs.get('date') or stamp),
                        )
                flushed_pos = pos

        def _emit_preserved_segment(seg_txt: str, seg_marks: List[dict]) -> None:
            node: Dict[str, Any] = {'type': 'text', 'text': seg_txt}
            if seg_marks:
                node['marks'] = copy.deepcopy(seg_marks)
            emitted_nodes.append(node)
            tm = _get_track_mark(seg_marks)
            if tm is not None:
                attrs = tm.get('attrs') or {}
                sig = (str(tm.get('type') or ''), str(attrs.get('changeId') or ''), str(attrs.get('author') or ''))
                if sig not in orig_track_sigs:
                    _record_preserved_mark(tm)
                    op = 'insert' if tm.get('type') == 'insertion' else 'delete'
                    _append_hunk(
                        op,
                        seg_txt,
                        str(attrs.get('changeId') or ''),
                        str(attrs.get('author') or eff_author),
                        str(attrs.get('date') or stamp),
                    )
                    return
            _append_hunk('equal', seg_txt, '')

        def _emit_delete_tokens(toks: List[dict]) -> None:
            nonlocal deletions_count, modified
            has_text_or_atom = any(
                t['kind'] == 'text' or (t['node'].get('type') != 'hardBreak' and _node_plain_text(t['node']))
                for t in toks
            )
            if not has_text_or_atom:
                if any(t['kind'] == 'atom' for t in toks):
                    modified = True
                return
            cid = _next_id()
            emitted_any_mark = False
            for tok in toks:
                if tok['kind'] == 'text':
                    for seg_txt, seg_marks in tok['segments']:
                        if not seg_txt:
                            continue
                        marks = _strip_track_marks(seg_marks)
                        marks.append(_make_track_mark('deletion', cid, eff_author, stamp))
                        emitted_nodes.append({'type': 'text', 'text': seg_txt, 'marks': marks})
                        emitted_any_mark = True
                    _append_hunk('delete', tok['text'], cid)
                else:
                    atom = tok['node']
                    atom_txt = _node_plain_text(atom)
                    if atom_txt:
                        marks = [_make_track_mark('deletion', cid, eff_author, stamp)]
                        emitted_nodes.append({'type': 'text', 'text': atom_txt, 'marks': marks})
                        emitted_any_mark = True
                        _append_hunk('delete', atom_txt, cid)
            if emitted_any_mark:
                deletions_count += 1
                modified = True

        def _emit_rev_insert_tokens(toks: List[dict]) -> None:
            nonlocal insertions_count, modified
            new_cid: Optional[str] = None
            emitted_any_new = False
            for rtok in toks:
                _flush_ins_up_to(rtok['char_start'])
                if rtok['kind'] == 'text':
                    for seg_txt, seg_marks in rtok['segments']:
                        if not seg_txt:
                            continue
                        tm = _get_track_mark(seg_marks)
                        if tm is not None:
                            _emit_preserved_segment(seg_txt, seg_marks)
                        else:
                            if new_cid is None:
                                new_cid = _next_id()
                            marks = _strip_track_marks(seg_marks)
                            marks.append(_make_track_mark('insertion', new_cid, eff_author, stamp))
                            emitted_nodes.append({'type': 'text', 'text': seg_txt, 'marks': marks})
                            emitted_any_new = True
                            _append_hunk('insert', seg_txt, new_cid)
                else:
                    atom = copy.deepcopy(rtok['node'])
                    emitted_nodes.append(atom)
                    modified = True
                    atom_txt = _node_plain_text(atom)
                    if atom_txt:
                        _append_hunk('insert', atom_txt, new_cid or '')
            if emitted_any_new:
                insertions_count += 1
                modified = True

        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
            if tag == 'equal':
                for otok, rtok in zip(orig_tokens[i1:i2], rev_pre_tokens[j1:j2]):
                    _flush_ins_up_to(rtok['char_start'])
                    if rtok['kind'] == 'text':
                        rtok_has_new_track = any(
                            _get_track_mark(sm) is not None for _, sm in rtok['segments']
                        )
                        if rtok_has_new_track:
                            for seg_txt, seg_marks in rtok['segments']:
                                _emit_preserved_segment(seg_txt, seg_marks)
                        else:
                            src_tok = otok if otok['kind'] == 'text' else rtok
                            for seg_txt, seg_marks in src_tok['segments']:
                                node: Dict[str, Any] = {'type': 'text', 'text': seg_txt}
                                if seg_marks:
                                    node['marks'] = copy.deepcopy(seg_marks)
                                emitted_nodes.append(node)
                            _append_hunk('equal', src_tok['text'], '')
                    else:
                        atom = copy.deepcopy(otok['node'] if otok['kind'] == 'atom' else rtok['node'])
                        emitted_nodes.append(atom)
                        _append_hunk('equal', _node_plain_text(atom), '')
            elif tag == 'delete':
                _emit_delete_tokens(orig_tokens[i1:i2])
            elif tag == 'insert':
                _emit_rev_insert_tokens(rev_pre_tokens[j1:j2])
            elif tag == 'replace':
                _emit_delete_tokens(orig_tokens[i1:i2])
                _emit_rev_insert_tokens(rev_pre_tokens[j1:j2])

        _flush_ins_up_to(len(full_text))

        out_blk: Dict[str, Any] = {'type': orig_blk['type']}
        if orig_blk.get('attrs'):
            out_blk['attrs'] = copy.deepcopy(orig_blk['attrs'])
        merged_inline = _merge_inline_nodes(emitted_nodes)
        if merged_inline:
            out_blk['content'] = merged_inline
        return out_blk, modified, hunks

    def _diff_markable_textblock(orig_blk: dict, rev_blk: dict) -> Tuple[dict, bool, List[dict]]:
        nonlocal insertions_count, deletions_count
        if orig_blk == rev_blk:
            return copy.deepcopy(orig_blk), False, []
        if _has_authored_track_marks(rev_blk):
            return _diff_markable_textblock_preserving_marks(orig_blk, rev_blk)

        orig_content = orig_blk.get('content') or []
        rev_content = rev_blk.get('content') or []

        orig_tokens = _tokenize_inline(orig_content)
        rev_tokens = _tokenize_inline(rev_content)

        # Preserve crossRef atoms when revised markdown emits matching plain text
        crossref_orig = [
            t for t in orig_tokens
            if t['kind'] == 'atom' and t['node'].get('type') == 'crossRef' and _node_plain_text(t['node'])
        ]
        if crossref_orig and rev_tokens:
            rev_work = list(rev_tokens)
            search_from = 0
            for ctok in crossref_orig:
                target_txt = _node_plain_text(ctok['node'])
                matched_span: Optional[Tuple[int, int]] = None
                for a in range(search_from, len(rev_work)):
                    if rev_work[a]['kind'] != 'text':
                        continue
                    acc = ''
                    for b in range(a, len(rev_work)):
                        if rev_work[b]['kind'] != 'text':
                            break
                        acc += rev_work[b]['text']
                        if acc == target_txt:
                            matched_span = (a, b + 1)
                            break
                        if not target_txt.startswith(acc):
                            break
                    if matched_span is not None:
                        break
                if matched_span is not None:
                    sa, sb = matched_span
                    rev_work[sa:sb] = [{
                        'key': ctok['key'],
                        'kind': 'atom',
                        'node': copy.deepcopy(ctok['node']),
                    }]
                    search_from = sa + 1
            rev_tokens = rev_work

        def _token_comment_marks_by_char(tok: dict) -> List[List[dict]]:
            if tok.get('kind') != 'text':
                return []
            per_char: List[List[dict]] = []
            for seg_txt, seg_marks in tok.get('segments') or ():
                cmarks = [
                    copy.deepcopy(m)
                    for m in (seg_marks or ())
                    if isinstance(m, dict) and m.get('type') == 'comment'
                ]
                for _ in seg_txt:
                    per_char.append(cmarks)
            return per_char

        def _merge_comment_marks_onto_token(otok: dict, rtok: dict) -> Tuple[dict, bool]:
            if otok.get('kind') != 'text' or rtok.get('kind') != 'text':
                return otok, False
            r_chars = _token_comment_marks_by_char(rtok)
            if not any(r_chars):
                return otok, False
            o_chars: List[Tuple[str, List[dict]]] = []
            for seg_txt, seg_marks in otok.get('segments') or ():
                for ch in seg_txt:
                    o_chars.append((ch, [copy.deepcopy(m) for m in (seg_marks or ()) if isinstance(m, dict)]))
            if len(o_chars) != len(r_chars):
                return otok, False
            changed = False
            merged_chars: List[Tuple[str, List[dict]]] = []
            for (ch, o_marks), r_cmarks in zip(o_chars, r_chars):
                if r_cmarks:
                    existing_cids = {
                        str((m.get('attrs') or {}).get('commentId') or '').strip()
                        for m in o_marks
                        if isinstance(m, dict) and m.get('type') == 'comment'
                    }
                    for rm in r_cmarks:
                        rcid = str((rm.get('attrs') or {}).get('commentId') or '').strip()
                        if rcid and rcid not in existing_cids:
                            o_marks.append(copy.deepcopy(rm))
                            existing_cids.add(rcid)
                            changed = True
                merged_chars.append((ch, o_marks))
            if not changed:
                return otok, False
            new_segs: List[Tuple[str, List[dict]]] = []
            cur_txt: List[str] = [merged_chars[0][0]]
            cur_marks = merged_chars[0][1]
            for ch, mlist in merged_chars[1:]:
                if mlist == cur_marks:
                    cur_txt.append(ch)
                else:
                    new_segs.append((''.join(cur_txt), cur_marks))
                    cur_txt = [ch]
                    cur_marks = mlist
            new_segs.append((''.join(cur_txt), cur_marks))
            new_tok = dict(otok)
            new_tok['segments'] = new_segs
            return new_tok, True

        def _merge_comment_marks_for_equal_tokens(
            orig_toks: List[dict],
            rev_toks: List[dict],
        ) -> Tuple[List[dict], bool]:
            out_toks: List[dict] = []
            any_changed = False
            for otok, rtok in zip(orig_toks, rev_toks):
                mtok, chg = _merge_comment_marks_onto_token(otok, rtok)
                out_toks.append(mtok)
                if chg:
                    any_changed = True
            return out_toks, any_changed

        orig_keys = [t['key'] for t in orig_tokens]
        rev_keys = [t['key'] for t in rev_tokens]

        if orig_keys == rev_keys:
            merged_toks, comments_merged = _merge_comment_marks_for_equal_tokens(orig_tokens, rev_tokens)
            if not comments_merged:
                return copy.deepcopy(orig_blk), False, []
            rebuilt_nodes: List[dict] = []
            for tok in merged_toks:
                if tok['kind'] == 'text':
                    for seg_txt, seg_marks in tok['segments']:
                        node: Dict[str, Any] = {'type': 'text', 'text': seg_txt}
                        if seg_marks:
                            node['marks'] = copy.deepcopy(seg_marks)
                        rebuilt_nodes.append(node)
                else:
                    rebuilt_nodes.append(copy.deepcopy(tok['node']))
            out_blk: Dict[str, Any] = {'type': orig_blk['type']}
            if orig_blk.get('attrs'):
                out_blk['attrs'] = copy.deepcopy(orig_blk['attrs'])
            merged_inline = _merge_inline_nodes(rebuilt_nodes)
            if merged_inline:
                out_blk['content'] = merged_inline
            return out_blk, False, []

        matcher = difflib.SequenceMatcher(None, orig_keys, rev_keys, autojunk=False)
        emitted_nodes: List[dict] = []
        hunks: List[dict] = []
        modified = False

        def _append_hunk(op: str, text: str, cid: str) -> None:
            if not text:
                return
            if hunks and hunks[-1]['op'] == op and hunks[-1]['changeId'] == cid:
                hunks[-1]['text'] += text
            else:
                hunks.append({
                    'op': op,
                    'text': text,
                    'changeId': cid,
                    'author': eff_author,
                    'date': stamp,
                })

        def _emit_equal_tokens(toks: List[dict]) -> None:
            for tok in toks:
                if tok['kind'] == 'text':
                    for seg_txt, seg_marks in tok['segments']:
                        node: Dict[str, Any] = {'type': 'text', 'text': seg_txt}
                        if seg_marks:
                            node['marks'] = copy.deepcopy(seg_marks)
                        emitted_nodes.append(node)
                    _append_hunk('equal', tok['text'], '')
                else:
                    atom = copy.deepcopy(tok['node'])
                    emitted_nodes.append(atom)
                    _append_hunk('equal', _node_plain_text(atom), '')

        def _emit_delete_tokens(toks: List[dict]) -> None:
            nonlocal deletions_count, modified
            # Check if there is anything visible to mark as deleted
            has_text_or_atom = any(
                t['kind'] == 'text' or (t['node'].get('type') != 'hardBreak' and _node_plain_text(t['node']))
                for t in toks
            )
            if not has_text_or_atom:
                if any(t['kind'] == 'atom' for t in toks):
                    modified = True
                return
            cid = _next_id()
            emitted_any_mark = False
            for tok in toks:
                if tok['kind'] == 'text':
                    for seg_txt, seg_marks in tok['segments']:
                        if not seg_txt:
                            continue
                        marks = _strip_track_marks(seg_marks)
                        marks.append(_make_track_mark('deletion', cid, eff_author, stamp))
                        emitted_nodes.append({'type': 'text', 'text': seg_txt, 'marks': marks})
                        emitted_any_mark = True
                    _append_hunk('delete', tok['text'], cid)
                else:
                    atom = tok['node']
                    atom_txt = _node_plain_text(atom)
                    if atom_txt:
                        marks = [_make_track_mark('deletion', cid, eff_author, stamp)]
                        emitted_nodes.append({'type': 'text', 'text': atom_txt, 'marks': marks})
                        emitted_any_mark = True
                        _append_hunk('delete', atom_txt, cid)
            if emitted_any_mark:
                deletions_count += 1
                modified = True

        def _emit_insert_tokens(toks: List[dict]) -> None:
            nonlocal insertions_count, modified
            has_text = any(
                t['kind'] == 'text' and any(seg_txt for seg_txt, _ in t['segments'])
                for t in toks
            )
            cid = _next_id() if has_text else ''
            emitted_any_mark = False
            for tok in toks:
                if tok['kind'] == 'text':
                    for seg_txt, seg_marks in tok['segments']:
                        if not seg_txt:
                            continue
                        marks = _strip_track_marks(seg_marks)
                        marks.append(_make_track_mark('insertion', cid, eff_author, stamp))
                        emitted_nodes.append({'type': 'text', 'text': seg_txt, 'marks': marks})
                        emitted_any_mark = True
                    _append_hunk('insert', tok['text'], cid)
                else:
                    atom = copy.deepcopy(tok['node'])
                    emitted_nodes.append(atom)
                    modified = True
                    atom_txt = _node_plain_text(atom)
                    if atom_txt:
                        _append_hunk('insert', atom_txt, cid)
            if emitted_any_mark:
                insertions_count += 1
                modified = True

        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
            if tag == 'equal':
                eq_toks, _ = _merge_comment_marks_for_equal_tokens(
                    orig_tokens[i1:i2],
                    rev_tokens[j1:j2],
                )
                _emit_equal_tokens(eq_toks)
            elif tag == 'delete':
                _emit_delete_tokens(orig_tokens[i1:i2])
            elif tag == 'insert':
                _emit_insert_tokens(rev_tokens[j1:j2])
            elif tag == 'replace':
                del_slice = orig_tokens[i1:i2]
                ins_slice = rev_tokens[j1:j2]
                # Preserve crossRef atoms when markdown revision emits matching plain text
                has_crossref = any(
                    t['kind'] == 'atom' and t['node'].get('type') == 'crossRef'
                    for t in del_slice
                )
                if has_crossref:
                    del_plain = ''.join(
                        t['text'] if t['kind'] == 'text' else _node_plain_text(t['node'])
                        for t in del_slice
                    )
                    ins_plain = ''.join(
                        t['text'] if t['kind'] == 'text' else _node_plain_text(t['node'])
                        for t in ins_slice
                    )
                    if del_plain == ins_plain:
                        _emit_equal_tokens(del_slice)
                        continue
                _emit_delete_tokens(del_slice)
                _emit_insert_tokens(ins_slice)

        out_blk: Dict[str, Any] = {'type': orig_blk['type']}
        if orig_blk.get('attrs'):
            out_blk['attrs'] = copy.deepcopy(orig_blk['attrs'])
        merged_inline = _merge_inline_nodes(emitted_nodes)
        if merged_inline:
            out_blk['content'] = merged_inline
        return out_blk, modified, hunks

    def _diff_codeblock(orig_blk: dict, rev_blk: dict) -> Tuple[dict, bool, List[dict]]:
        orig_txt = _node_plain_text(orig_blk)
        rev_txt = _node_plain_text(rev_blk)
        out_blk: Dict[str, Any] = {'type': 'codeBlock'}
        if orig_blk.get('attrs'):
            out_blk['attrs'] = copy.deepcopy(orig_blk['attrs'])
        elif rev_blk.get('attrs'):
            out_blk['attrs'] = copy.deepcopy(rev_blk['attrs'])

        if orig_txt == rev_txt:
            if orig_blk.get('content'):
                out_blk['content'] = copy.deepcopy(orig_blk['content'])
            return out_blk, False, []

        if rev_txt:
            out_blk['content'] = [{'type': 'text', 'text': rev_txt}]
        hunks = compute_track_change_hunks(orig_txt, rev_txt, author=eff_author, date=stamp)
        return out_blk, True, hunks

    def _align_container_children(orig_children: List[dict], rev_children: List[dict]) -> Tuple[List[dict], bool]:
        merged_children: List[dict] = []
        any_changed = False
        for op, o_node, r_node in _align_block_sequences(orig_children, rev_children):
            if op == 'match' and o_node is not None and r_node is not None:
                m_node, child_changed, _ = _merge_matched_block(o_node, r_node)
                merged_children.append(m_node)
                if child_changed:
                    any_changed = True
            elif op == 'delete' and o_node is not None:
                d_node, _ = _make_deleted_node(o_node)
                merged_children.append(d_node)
                any_changed = True
            elif op == 'insert' and r_node is not None:
                i_node, _ = _make_inserted_node(r_node)
                merged_children.append(i_node)
                any_changed = True
        return merged_children, any_changed

    def _merge_table_row(orig_row: dict, rev_row: dict) -> Tuple[dict, bool]:
        orig_cells = orig_row.get('content') or []
        rev_cells = rev_row.get('content') or []
        out_row: Dict[str, Any] = {'type': orig_row.get('type') or 'tableRow'}
        if orig_row.get('attrs'):
            out_row['attrs'] = copy.deepcopy(orig_row['attrs'])

        any_changed = False
        merged_cells: List[dict] = []

        if len(orig_cells) == len(rev_cells):
            cell_ops: List[Tuple[str, Optional[dict], Optional[dict]]] = [
                ('match', oc, rc) for oc, rc in zip(orig_cells, rev_cells)
            ]
        else:
            cell_ops = _align_block_sequences(orig_cells, rev_cells)

        for op, o_cell, r_cell in cell_ops:
            if op == 'match' and o_cell is not None and r_cell is not None:
                out_cell: Dict[str, Any] = {'type': o_cell.get('type') or 'tableCell'}
                if o_cell.get('attrs'):
                    out_cell['attrs'] = copy.deepcopy(o_cell['attrs'])
                c_blocks, c_changed = _align_container_children(
                    o_cell.get('content') or [],
                    r_cell.get('content') or [],
                )
                if c_blocks:
                    out_cell['content'] = c_blocks
                merged_cells.append(out_cell)
                if c_changed:
                    any_changed = True
            elif op == 'delete' and o_cell is not None:
                d_cell, _ = _make_deleted_node(o_cell)
                merged_cells.append(d_cell)
                any_changed = True
            elif op == 'insert' and r_cell is not None:
                i_cell, _ = _make_inserted_node(r_cell)
                merged_cells.append(i_cell)
                any_changed = True

        if merged_cells:
            out_row['content'] = merged_cells
        return out_row, any_changed

    def _merge_matched_block(orig_blk: dict, rev_blk: dict) -> Tuple[dict, bool, List[dict]]:
        btype = str(orig_blk.get('type') or '')
        if btype in _MARKABLE_TEXTBLOCK_TYPES:
            return _diff_markable_textblock(orig_blk, rev_blk)

        if btype == 'codeBlock':
            return _diff_codeblock(orig_blk, rev_blk)

        if btype in _LIST_CONTAINER_TYPES:
            out_list: Dict[str, Any] = {'type': btype}
            if orig_blk.get('attrs'):
                out_list['attrs'] = copy.deepcopy(orig_blk['attrs'])
            merged_items, any_changed = _align_container_children(
                orig_blk.get('content') or [],
                rev_blk.get('content') or [],
            )
            if merged_items:
                out_list['content'] = merged_items
            if any_changed and _has_authored_track_marks(out_list):
                hunks = _collect_node_hunks(out_list, eff_author, stamp)
            elif any_changed:
                hunks = compute_track_change_hunks(
                    _node_plain_text(orig_blk), _node_plain_text(rev_blk),
                    author=eff_author, date=stamp,
                )
            else:
                hunks = []
            return out_list, any_changed, hunks

        if btype in ('listItem', 'taskItem', 'blockquote'):
            out_box: Dict[str, Any] = {'type': btype}
            attrs = copy.deepcopy(orig_blk.get('attrs') or {})
            if btype == 'taskItem' and isinstance(rev_blk.get('attrs'), dict) and 'checked' in rev_blk['attrs']:
                attrs['checked'] = bool(rev_blk['attrs']['checked'])
            if attrs:
                out_box['attrs'] = attrs
            merged_inner, any_changed = _align_container_children(
                orig_blk.get('content') or [],
                rev_blk.get('content') or [],
            )
            if merged_inner:
                out_box['content'] = merged_inner
            if any_changed and _has_authored_track_marks(out_box):
                hunks = _collect_node_hunks(out_box, eff_author, stamp)
            elif any_changed:
                hunks = compute_track_change_hunks(
                    _node_plain_text(orig_blk), _node_plain_text(rev_blk),
                    author=eff_author, date=stamp,
                )
            else:
                hunks = []
            return out_box, any_changed, hunks

        if btype == 'table':
            out_tbl: Dict[str, Any] = {'type': 'table'}
            if orig_blk.get('attrs'):
                out_tbl['attrs'] = copy.deepcopy(orig_blk['attrs'])
            orig_rows = orig_blk.get('content') or []
            rev_rows = rev_blk.get('content') or []
            merged_rows: List[dict] = []
            any_changed = False
            for op, o_row, r_row in _align_block_sequences(orig_rows, rev_rows):
                if op == 'match' and o_row is not None and r_row is not None:
                    m_row, row_changed = _merge_table_row(o_row, r_row)
                    merged_rows.append(m_row)
                    if row_changed:
                        any_changed = True
                elif op == 'delete' and o_row is not None:
                    d_row, _ = _make_deleted_node(o_row)
                    merged_rows.append(d_row)
                    any_changed = True
                elif op == 'insert' and r_row is not None:
                    i_row, _ = _make_inserted_node(r_row)
                    merged_rows.append(i_row)
                    any_changed = True
            if merged_rows:
                row_widths = [
                    sum(max(1, int((c.get('attrs') or {}).get('colspan') or 1)) for c in (r.get('content') or []))
                    for r in merged_rows
                ]
                max_cols = max(row_widths, default=0)
                if max_cols > 0:
                    for r, w in zip(merged_rows, row_widths):
                        if w < max_cols:
                            cells = list(r.get('content') or [])
                            for _ in range(max_cols - w):
                                cells.append({'type': 'tableCell', 'content': [{'type': 'paragraph'}]})
                            r['content'] = cells
                out_tbl['content'] = merged_rows
            if any_changed and _has_authored_track_marks(out_tbl):
                hunks = _collect_node_hunks(out_tbl, eff_author, stamp)
            elif any_changed:
                hunks = compute_track_change_hunks(
                    _node_plain_text(orig_blk), _node_plain_text(rev_blk),
                    author=eff_author, date=stamp,
                )
            else:
                hunks = []
            return out_tbl, any_changed, hunks

        # Exact-matched non-textblock atom/leaf (horizontalRule, pageBreak, sectionBreak, image, mathBlock)
        return copy.deepcopy(orig_blk), False, []

    merged_blocks: List[dict] = []
    preview_items: List[dict] = []
    blocks_modified = 0
    blocks_inserted = 0
    blocks_deleted = 0

    for op, o_blk, r_blk in _align_block_sequences(orig_blocks, rev_blocks):
        if op == 'match' and o_blk is not None and r_blk is not None:
            merged_blk, was_modified, hunks = _merge_matched_block(o_blk, r_blk)
            merged_blocks.append(merged_blk)
            before_txt = _node_plain_text(o_blk)
            after_txt = _node_plain_text(r_blk)
            btype = str(o_blk.get('type') or 'paragraph')
            if was_modified:
                blocks_modified += 1
                preview_items.append({
                    'kind': 'modified',
                    'block_type': btype,
                    'before': before_txt,
                    'after': after_txt,
                    'hunks': hunks,
                })
            else:
                preview_items.append({
                    'kind': 'unchanged',
                    'block_type': btype,
                    'before': before_txt,
                    'after': after_txt,
                    'hunks': [],
                })
        elif op == 'delete' and o_blk is not None:
            del_blk, cid = _make_deleted_node(o_blk)
            merged_blocks.append(del_blk)
            blocks_deleted += 1
            before_txt = _node_plain_text(o_blk)
            preview_items.append({
                'kind': 'deleted',
                'block_type': str(o_blk.get('type') or 'paragraph'),
                'before': before_txt,
                'after': '',
                'hunks': [{
                    'op': 'delete',
                    'text': before_txt,
                    'changeId': cid or '',
                    'author': eff_author,
                    'date': stamp,
                }] if before_txt else [],
            })
        elif op == 'insert' and r_blk is not None:
            ins_blk, cid = _make_inserted_node(r_blk)
            merged_blocks.append(ins_blk)
            blocks_inserted += 1
            after_txt = _node_plain_text(r_blk)
            if _has_authored_track_marks(r_blk):
                ins_hunks = _collect_node_hunks(ins_blk, eff_author, stamp)
            else:
                ins_hunks = [{
                    'op': 'insert',
                    'text': after_txt,
                    'changeId': cid or '',
                    'author': eff_author,
                    'date': stamp,
                }] if after_txt else []
            preview_items.append({
                'kind': 'inserted',
                'block_type': str(r_blk.get('type') or 'paragraph'),
                'before': '',
                'after': after_txt,
                'hunks': ins_hunks,
            })

    if not merged_blocks:
        merged_blocks = [{'type': 'paragraph'}]

    return {
        'merged_doc': {'type': 'doc', 'content': merged_blocks},
        'blocks_modified': blocks_modified,
        'blocks_inserted': blocks_inserted,
        'blocks_deleted': blocks_deleted,
        'insertions_count': insertions_count,
        'deletions_count': deletions_count,
        'preview_items': preview_items,
    }


def compute_ast_track_changes(
    original_doc: dict,
    revised_markdown: str,
    author: str = 'AI Assistant',
    date: Optional[str] = None,
) -> dict:
    """Compute structural AST-level track changes between a ProseMirror doc and revised Markdown."""
    from core.markdown_ast import markdown_to_prosemirror

    if isinstance(original_doc, dict) and isinstance(original_doc.get('doc'), dict):
        doc_node = original_doc['doc']
    elif isinstance(original_doc, dict):
        doc_node = original_doc
    else:
        doc_node = {'type': 'doc', 'content': []}

    orig_blocks: List[dict] = doc_node.get('content') or []

    raw_rev = (revised_markdown or '').replace('\r\n', '\n').replace('\r', '\n').strip()
    stripped_rev = _strip_comment_action_blocks(raw_rev) if raw_rev else ''
    rev_lines = stripped_rev.split('\n') if stripped_rev else []
    rev_fence_blocks = _find_fenced_blocks(rev_lines) if rev_lines else []
    if (
        len(rev_fence_blocks) == 1
        and rev_fence_blocks[0][2]
        and rev_fence_blocks[0][2] not in _REWRITE_FENCE_LABELS
        and any(isinstance(b, dict) and b.get('type') == 'codeBlock' for b in orig_blocks)
        and not any(
            ln.strip()
            for idx, ln in enumerate(rev_lines)
            if idx < rev_fence_blocks[0][0] or idx > rev_fence_blocks[0][1]
        )
    ):
        revised_md = stripped_rev
    else:
        revised_md = extract_ai_rewrite_text(revised_markdown or '')
    if revised_md.strip():
        rev_payload = markdown_to_prosemirror(revised_md)
        rev_blocks: List[dict] = (rev_payload.get('doc') or {}).get('content') or []
    else:
        has_orig_content = any(
            _node_plain_text(b).strip() or b.get('type') not in _TEXTBLOCK_TYPES
            for b in orig_blocks
            if isinstance(b, dict)
        )
        rev_blocks = [] if has_orig_content else copy.deepcopy(orig_blocks)

    return compute_ast_track_changes_from_docs(
        doc_node,
        {'type': 'doc', 'content': rev_blocks},
        author=author or 'AI Assistant',
        date=date,
    )
