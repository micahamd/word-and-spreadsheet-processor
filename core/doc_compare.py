"""Document comparison and combine engine (AST-to-AST track changes & comment merging)."""

from __future__ import annotations

from collections import Counter
import copy
import os
from pathlib import Path
import re
from typing import Any, Dict, List, Optional, Tuple
import zipfile

from lxml import etree

import comments_manager
from core.ai_suggestions import compute_ast_track_changes_from_docs


_CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
_DC_NS = "http://purl.org/dc/elements/1.1/"
_GENERIC_AUTHORS = {"", "python-docx", "user"}
_TEXTBLOCK_TYPES = {"paragraph", "heading", "caption"}


def _is_non_generic_author(name: Any) -> str:
    """Return stripped author name if non-empty and not a generic placeholder, else ''."""
    cleaned = str(name or "").strip()
    if cleaned.lower() in _GENERIC_AUTHORS:
        return ""
    return cleaned


def _pick_most_common_author(candidates: List[str]) -> str:
    """Return most frequent non-generic author preserving first-seen order on ties."""
    filtered = [_is_non_generic_author(c) for c in candidates]
    filtered = [c for c in filtered if c]
    if not filtered:
        return ""
    counts = Counter(filtered)
    best = filtered[0]
    best_count = counts[best]
    for name in filtered[1:]:
        if counts[name] > best_count:
            best = name
            best_count = counts[name]
    return best


def _collect_doc_track_authors(node: Any, out: List[str]) -> None:
    """Recursively collect authors from ``insertion``/``deletion`` marks inside ``node``."""
    if not isinstance(node, dict):
        return
    if node.get("type") == "text":
        for m in node.get("marks") or ():
            if isinstance(m, dict) and m.get("type") in ("insertion", "deletion"):
                author = _is_non_generic_author((m.get("attrs") or {}).get("author"))
                if author:
                    out.append(author)
        return
    for ch in node.get("content") or ():
        _collect_doc_track_authors(ch, out)


def detect_docx_author(filepath: str, payload: Optional[dict] = None) -> str:
    """Detect collaborator author from ``docProps/core.xml``, payload metadata, or filename.

    Checks ``cp:lastModifiedBy`` then ``dc:creator`` inside ``docProps/core.xml`` for
    ``.docx`` files on disk, ignoring empty or generic ``"python-docx"`` / ``"User"``
    values. Falls back to non-generic authors in ``payload`` comments/replies and
    tracked changes, then to the filename stem or ``"Collaborator"``.
    """
    if filepath and str(filepath).lower().endswith(".docx") and os.path.isfile(filepath):
        parser = etree.XMLParser(resolve_entities=False, no_network=True)
        try:
            with zipfile.ZipFile(filepath) as zf:
                if "docProps/core.xml" in zf.namelist():
                    root = etree.fromstring(zf.read("docProps/core.xml"), parser)
                    for tag in (f"{{{_CP_NS}}}lastModifiedBy", f"{{{_DC_NS}}}creator"):
                        el = root.find(tag)
                        if el is not None:
                            candidate = _is_non_generic_author(el.text)
                            if candidate:
                                return candidate
        except Exception:
            pass

    if isinstance(payload, dict):
        comment_authors: List[str] = []
        for th in payload.get("comments") or ():
            if not isinstance(th, dict):
                continue
            a = _is_non_generic_author(th.get("author"))
            if a:
                comment_authors.append(a)
            for rep in th.get("replies") or ():
                if isinstance(rep, dict):
                    ra = _is_non_generic_author(rep.get("author"))
                    if ra:
                        comment_authors.append(ra)
        picked = _pick_most_common_author(comment_authors)
        if picked:
            return picked

        track_authors: List[str] = []
        doc_node = payload.get("doc") if isinstance(payload.get("doc"), dict) else payload
        _collect_doc_track_authors(doc_node, track_authors)
        picked = _pick_most_common_author(track_authors)
        if picked:
            return picked

    if filepath:
        stem = Path(filepath).stem.strip()
        if stem:
            return stem
    return "Collaborator"


def _iter_textblocks(node: Any):
    """Yield textblock AST dicts in document order."""
    if not isinstance(node, dict):
        return
    ntype = str(node.get("type") or "")
    content = node.get("content")
    if ntype in _TEXTBLOCK_TYPES:
        yield node
        return
    if ntype == "blockquote" and isinstance(content, list) and any(
        isinstance(ch, dict) and ch.get("type") == "text" for ch in content
    ):
        yield node
        return
    if isinstance(content, list):
        for ch in content:
            yield from _iter_textblocks(ch)


def _is_deleted_text_node(node: dict) -> bool:
    for m in node.get("marks") or ():
        if isinstance(m, dict) and m.get("type") == "deletion":
            return True
    return False


def _contiguous_nondeleted_runs(content: List[dict]) -> List[Tuple[str, List[Tuple[int, int, int]]]]:
    """Group contiguous non-deleted text nodes in ``content`` into searchable runs.

    Returns a list of ``(full_text, [(content_idx, start_off, end_off), ...])``.
    Deleted text nodes are skipped without breaking contiguity; non-text inline atoms
    break contiguity.
    """
    runs: List[Tuple[str, List[Tuple[int, int, int]]]] = []
    cur_parts: List[str] = []
    cur_spans: List[Tuple[int, int, int]] = []
    cur_offset = 0

    def _flush() -> None:
        nonlocal cur_parts, cur_spans, cur_offset
        if cur_spans:
            runs.append(("".join(cur_parts), cur_spans))
        cur_parts = []
        cur_spans = []
        cur_offset = 0

    for idx, node in enumerate(content):
        if not isinstance(node, dict):
            continue
        if node.get("type") == "text":
            if _is_deleted_text_node(node):
                continue
            txt = str(node.get("text") or "")
            if not txt:
                continue
            start_off = cur_offset
            end_off = cur_offset + len(txt)
            cur_parts.append(txt)
            cur_spans.append((idx, start_off, end_off))
            cur_offset = end_off
        else:
            _flush()
    _flush()
    return runs


def _collapsed_ws_find(haystack: str, needle: str) -> Optional[Tuple[int, int]]:
    """Find ``needle`` in ``haystack`` with collapsed whitespace (case-insensitive fallback).

    Returns ``(start_idx, end_idx)`` in ``haystack`` coordinates, or None.
    """
    norm_needle = re.sub(r"\s+", " ", needle).strip()
    if not norm_needle:
        return None

    norm_chars: List[str] = []
    orig_starts: List[int] = []
    orig_ends: List[int] = []
    i = 0
    n = len(haystack)
    while i < n:
        if haystack[i].isspace():
            j = i
            while j < n and haystack[j].isspace():
                j += 1
            if norm_chars and j < n:
                norm_chars.append(" ")
                orig_starts.append(i)
                orig_ends.append(j)
            i = j
        else:
            norm_chars.append(haystack[i])
            orig_starts.append(i)
            orig_ends.append(i + 1)
            i += 1

    norm_hay = "".join(norm_chars)
    pos = norm_hay.find(norm_needle)
    if pos < 0:
        pos = norm_hay.lower().find(norm_needle.lower())
    if pos < 0:
        return None
    end_pos = pos + len(norm_needle) - 1
    return (orig_starts[pos], orig_ends[end_pos])


def _apply_comment_mark_to_span(
    tb: dict,
    spans: List[Tuple[int, int, int]],
    match_start: int,
    match_end: int,
    cid: str,
) -> None:
    """Split boundary text nodes if needed and attach comment mark ``cid`` over ``[match_start, match_end)``."""
    content = tb.get("content") or []
    span_by_idx: Dict[int, Tuple[int, int]] = {
        cidx: (s_off, e_off)
        for cidx, s_off, e_off in spans
        if e_off > match_start and s_off < match_end
    }
    comment_mark = {"type": "comment", "attrs": {"commentId": cid}}
    new_content: List[dict] = []

    for cidx, node in enumerate(content):
        if cidx not in span_by_idx:
            new_content.append(node)
            continue
        s_off, e_off = span_by_idx[cidx]
        txt = str(node.get("text") or "")
        orig_marks = [copy.deepcopy(m) for m in (node.get("marks") or []) if isinstance(m, dict)]
        rel_start = max(0, match_start - s_off)
        rel_end = min(len(txt), match_end - s_off)

        if rel_start > 0:
            pre_node: Dict[str, Any] = {"type": "text", "text": txt[:rel_start]}
            if orig_marks:
                pre_node["marks"] = copy.deepcopy(orig_marks)
            new_content.append(pre_node)

        mid_marks = copy.deepcopy(orig_marks)
        has_cid = any(
            m.get("type") == "comment" and (m.get("attrs") or {}).get("commentId") == cid
            for m in mid_marks
        )
        if not has_cid:
            mid_marks.append(copy.deepcopy(comment_mark))
        new_content.append({"type": "text", "text": txt[rel_start:rel_end], "marks": mid_marks})

        if rel_end < len(txt):
            post_node: Dict[str, Any] = {"type": "text", "text": txt[rel_end:]}
            if orig_marks:
                post_node["marks"] = copy.deepcopy(orig_marks)
            new_content.append(post_node)

    tb["content"] = new_content


def _anchor_comment_in_doc(doc: dict, cid: str, quote: str) -> bool:
    """Anchor comment ``cid`` onto non-deleted text matching ``quote`` inside ``doc``.

    Searches each textblock in document order across three passes: exact match,
    case-insensitive match, and collapsed-whitespace match. Splits boundary text
    nodes when necessary and attaches ``{"type": "comment", "attrs": {"commentId": cid}}``.
    """
    if not isinstance(doc, dict) or not cid or not quote:
        return False

    doc_root = doc.get("doc") if isinstance(doc.get("doc"), dict) else doc
    blocks_runs: List[Tuple[dict, str, List[Tuple[int, int, int]]]] = []
    for tb in _iter_textblocks(doc_root):
        content = tb.get("content")
        if not isinstance(content, list) or not content:
            continue
        for full_text, spans in _contiguous_nondeleted_runs(content):
            if full_text:
                blocks_runs.append((tb, full_text, spans))

    if not blocks_runs:
        return False

    # Pass 1: exact match
    for tb, full_text, spans in blocks_runs:
        pos = full_text.find(quote)
        if pos >= 0:
            _apply_comment_mark_to_span(tb, spans, pos, pos + len(quote), cid)
            return True

    # Pass 2: case-insensitive match
    quote_low = quote.lower()
    for tb, full_text, spans in blocks_runs:
        pos = full_text.lower().find(quote_low)
        if pos >= 0:
            _apply_comment_mark_to_span(tb, spans, pos, pos + len(quote), cid)
            return True

    # Pass 3: collapsed-whitespace match
    for tb, full_text, spans in blocks_runs:
        hit = _collapsed_ws_find(full_text, quote)
        if hit is not None:
            _apply_comment_mark_to_span(tb, spans, hit[0], hit[1], cid)
            return True

    return False


def _norm_text_key(val: Any) -> str:
    return re.sub(r"\s+", " ", str(val or "")).strip().lower()


def _apply_comment_id_remap(node: Any, id_remap: Dict[str, str]) -> set:
    """Single-pass remap of inline comment marks according to ``id_remap``.

    Returns the subset of ``id_remap`` keys that matched at least one mark in ``node``.
    """
    matched: set = set()
    if not isinstance(node, dict) or not id_remap:
        return matched
    if node.get("type") == "text":
        for m in node.get("marks") or ():
            if isinstance(m, dict) and m.get("type") == "comment":
                attrs = m.get("attrs")
                if isinstance(attrs, dict):
                    cid = attrs.get("commentId")
                    if cid in id_remap:
                        attrs["commentId"] = id_remap[cid]
                        matched.add(cid)
        return matched
    for ch in node.get("content") or ():
        matched.update(_apply_comment_id_remap(ch, id_remap))
    return matched


def _strip_inline_comment_marks(node: Any, keep_ids: Optional[set] = None) -> None:
    """Remove ``comment`` marks from ``node`` except those whose ``commentId`` is in ``keep_ids``."""
    if not isinstance(node, dict):
        return
    if node.get("type") == "text":
        marks = node.get("marks")
        if isinstance(marks, list) and marks:
            kept = [
                m for m in marks
                if not (
                    isinstance(m, dict)
                    and m.get("type") == "comment"
                    and (keep_ids is None or (m.get("attrs") or {}).get("commentId") not in keep_ids)
                )
            ]
            if kept:
                node["marks"] = kept
            else:
                node.pop("marks", None)
        return
    for ch in node.get("content") or ():
        _strip_inline_comment_marks(ch, keep_ids=keep_ids)


def _threads_compatible_by_id(base_t: dict, rev_t: dict) -> bool:
    b_txt = _norm_text_key(base_t.get("text"))
    r_txt = _norm_text_key(rev_t.get("text"))
    if b_txt != r_txt:
        return False
    b_q = _norm_text_key(base_t.get("quote"))
    r_q = _norm_text_key(rev_t.get("quote"))
    if b_q == r_q or not b_q or not r_q:
        return True
    return b_q in r_q or r_q in b_q


def _merge_comment_threads(
    base_comments: list,
    rev_comments: list,
    merged_doc: dict,
) -> Tuple[List[dict], int, int]:
    """Merge collaborator comment threads and replies into ``base_comments``.

    Deduplicates existing threads by compatible ID or normalized ``(quote, text)``,
    merges unseen replies with fresh ``rN`` IDs, updates ``resolved`` state, and
    creates unique ``cN`` IDs for new collaborator threads (remapping inline marks
    in ``merged_doc`` or anchoring via ``_anchor_comment_in_doc``).
    """
    merged: List[dict] = copy.deepcopy(list(base_comments or []))
    base_ids = {
        str(t.get("id") or "").strip()
        for t in merged
        if isinstance(t, dict) and str(t.get("id") or "").strip()
    }

    by_id: Dict[str, dict] = {}
    by_qt: Dict[Tuple[str, str], dict] = {}
    for t in merged:
        if not isinstance(t, dict):
            continue
        tid = str(t.get("id") or "").strip()
        if tid:
            by_id[tid] = t
        qt = (_norm_text_key(t.get("quote")), _norm_text_key(t.get("text")))
        if qt != ("", "") and qt not in by_qt:
            by_qt[qt] = t

    comments_added = 0
    replies_added = 0
    id_remap: Dict[str, str] = {}
    pending_anchors: List[Tuple[str, str, str]] = []

    for rev_t in rev_comments or ():
        if not isinstance(rev_t, dict):
            continue
        rev_id = str(rev_t.get("id") or "").strip()
        qt_key = (_norm_text_key(rev_t.get("quote")), _norm_text_key(rev_t.get("text")))

        target_t: Optional[dict] = None
        if rev_id and rev_id in by_id and _threads_compatible_by_id(by_id[rev_id], rev_t):
            target_t = by_id[rev_id]
        elif qt_key != ("", "") and qt_key in by_qt:
            target_t = by_qt[qt_key]

        if target_t is not None:
            target_replies = target_t.setdefault("replies", [])
            seen_replies = {
                (
                    str(r.get("author") or "").strip().lower(),
                    str(r.get("text") or "").strip(),
                )
                for r in target_replies
                if isinstance(r, dict)
            }
            for rep in rev_t.get("replies") or ():
                if not isinstance(rep, dict):
                    continue
                rep_author = str(rep.get("author") or "")
                rep_text = str(rep.get("text") or "")
                dedup_key = (rep_author.strip().lower(), rep_text.strip())
                if dedup_key in seen_replies or (not rep_text.strip() and not rep_author.strip()):
                    continue
                seen_replies.add(dedup_key)
                new_rid = comments_manager.next_comment_id(target_replies, "r")
                initials = str(rep.get("initials") or "").strip() or comments_manager.make_initials(rep_author)
                target_replies.append({
                    "id": new_rid,
                    "author": rep_author,
                    "initials": initials,
                    "date": str(rep.get("date") or ""),
                    "text": rep_text,
                })
                replies_added += 1

            base_nonempty = bool(
                str(target_t.get("text") or "").strip() or str(target_t.get("quote") or "").strip()
            )
            if base_nonempty and "resolved" in rev_t:
                rev_resolved = bool(rev_t.get("resolved", False))
                if rev_resolved != bool(target_t.get("resolved", False)):
                    target_t["resolved"] = rev_resolved
            continue

        # Brand-new collaborator thread
        new_cid = comments_manager.next_comment_id(merged, "c")
        author = str(rev_t.get("author") or "")
        initials = str(rev_t.get("initials") or "").strip() or comments_manager.make_initials(author)
        quote = str(rev_t.get("quote") or "")
        new_replies: List[dict] = []
        seen_new_rep: set = set()
        for rep in rev_t.get("replies") or ():
            if not isinstance(rep, dict):
                continue
            rep_author = str(rep.get("author") or "")
            rep_text = str(rep.get("text") or "")
            dedup_key = (rep_author.strip().lower(), rep_text.strip())
            if dedup_key in seen_new_rep or (not rep_text.strip() and not rep_author.strip()):
                continue
            seen_new_rep.add(dedup_key)
            new_rid = comments_manager.next_comment_id(new_replies, "r")
            rep_init = str(rep.get("initials") or "").strip() or comments_manager.make_initials(rep_author)
            new_replies.append({
                "id": new_rid,
                "author": rep_author,
                "initials": rep_init,
                "date": str(rep.get("date") or ""),
                "text": rep_text,
            })

        new_thread = {
            "id": new_cid,
            "author": author,
            "initials": initials,
            "date": str(rev_t.get("date") or ""),
            "text": str(rev_t.get("text") or ""),
            "quote": quote,
            "context": str(rev_t.get("context") or ""),
            "in_table": bool(rev_t.get("in_table", False)),
            "resolved": bool(rev_t.get("resolved", False)),
            "replies": new_replies,
        }

        if rev_id and rev_id not in base_ids and rev_id not in id_remap:
            id_remap[rev_id] = new_cid
        pending_anchors.append((rev_id, new_cid, quote))

        merged.append(new_thread)
        by_id[new_cid] = new_thread
        if qt_key != ("", "") and qt_key not in by_qt:
            by_qt[qt_key] = new_thread
        comments_added += 1

    remapped_old_ids = _apply_comment_id_remap(merged_doc, id_remap)
    for rev_id, new_cid, quote in pending_anchors:
        if (not rev_id or rev_id not in remapped_old_ids) and quote:
            _anchor_comment_in_doc(merged_doc, new_cid, quote)

    return merged, comments_added, replies_added


def compare_and_combine_payloads(
    base_payload: dict,
    revised_payload: dict,
    *,
    collaborator_author: str = "Collaborator",
    include_comments: bool = True,
) -> dict:
    """Compare and combine ``revised_payload`` into ``base_payload`` with tracked changes and comments."""
    base_p = base_payload if isinstance(base_payload, dict) else {}
    rev_p = revised_payload if isinstance(revised_payload, dict) else {}

    base_doc = base_p.get("doc") if isinstance(base_p.get("doc"), dict) else (
        base_p if base_p.get("type") == "doc" else {"type": "doc", "content": []}
    )
    rev_doc = copy.deepcopy(
        rev_p.get("doc") if isinstance(rev_p.get("doc"), dict) else (
            rev_p if rev_p.get("type") == "doc" else {"type": "doc", "content": []}
        )
    )
    base_comments = list(base_p.get("comments") or [])
    rev_comments = copy.deepcopy(list(rev_p.get("comments") or []))

    if include_comments:
        base_by_id = {
            str(t.get("id") or "").strip(): t
            for t in base_comments
            if isinstance(t, dict) and str(t.get("id") or "").strip()
        }
        for idx, rev_t in enumerate(rev_comments):
            if not isinstance(rev_t, dict):
                continue
            rid = str(rev_t.get("id") or "").strip()
            if rid and rid in base_by_id and not _threads_compatible_by_id(base_by_id[rid], rev_t):
                tmp_id = f"__collab_tmp_{idx}_{rid}"
                rev_t["id"] = tmp_id
                _apply_comment_id_remap(rev_doc, {rid: tmp_id})
    else:
        base_ids = {
            str(t.get("id") or "").strip()
            for t in base_comments
            if isinstance(t, dict) and str(t.get("id") or "").strip()
        }
        _strip_inline_comment_marks(rev_doc, keep_ids=base_ids)

    diff_res = compute_ast_track_changes_from_docs(
        base_doc,
        rev_doc,
        author=collaborator_author or "Collaborator",
    )
    merged_doc = diff_res["merged_doc"]

    if include_comments:
        merged_comments, comments_added, replies_added = _merge_comment_threads(
            base_comments, rev_comments, merged_doc
        )
    else:
        merged_comments = copy.deepcopy(base_comments)
        comments_added = 0
        replies_added = 0

    return {
        "merged_doc": merged_doc,
        "merged_comments": merged_comments,
        "page_setup": copy.deepcopy(base_p.get("page_setup") or {}),
        "insertions_count": diff_res["insertions_count"],
        "deletions_count": diff_res["deletions_count"],
        "blocks_modified": diff_res["blocks_modified"],
        "blocks_inserted": diff_res["blocks_inserted"],
        "blocks_deleted": diff_res["blocks_deleted"],
        "comments_added": comments_added,
        "replies_added": replies_added,
        "preview_items": diff_res["preview_items"],
    }
