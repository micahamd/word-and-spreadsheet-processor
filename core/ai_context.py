"""Build a local, request-specific index. Never change the editor payload."""
import re

from .markdown_ast import prosemirror_to_markdown
from .ai_suggestions import format_comments_for_ai


def terms(text):
    return set(re.findall(r"\w{2,}", text.casefold()))


def _annotate(node, revisions, top_level=False):
    attrs = node.get("attrs") or {}
    if node.get("type") == "image":
        text_node = {"type": "text", "text": "[Image " + str(attrs.get("alt") or "") + "]"}
        return {"type": "paragraph", "content": [text_node]} if top_level else text_node
    if "content" in node:
        return dict(node, content=[_annotate(n, revisions, top_level=False) for n in node["content"]])
    if revisions and node.get("type") == "text":
        text = node["text"]
        keep = []
        for mark in node.get("marks", []):
            kind = mark["type"]
            if kind not in ("insertion", "deletion"):
                keep.append(mark)
                continue
            info = mark.get("attrs") or {}
            details = " ".join(str(info.get(k) or "") for k in ("changeId", "author", "date"))
            text = f"[{kind} {details.strip()}]{text}[/{kind}]"
        return dict(node, text=text, marks=keep)
    return node


def document_context(payload, query="", include_comments=True, revisions=False, limit=0, reference=False):
    words = terms(query)
    outline, chunks, stack = [], [], []
    section, heading_score = "Intro", 0
    for i, block in enumerate(payload["doc"].get("content", []), 1):
        body = prosemirror_to_markdown({"content": [_annotate(block, revisions, top_level=True)]},
                                       include_comments=include_comments).strip()
        if not body:
            continue
        if block.get("type") == "heading":
            level = int(block.get("attrs", {}).get("level") or 1)
            while stack and stack[-1][0] >= level:
                stack.pop()
            title = body.lstrip("# ").casefold()
            points = 40 if title and title in query.casefold() else 4 * len(terms(title) & words)
            section = f"S{i}"
            if section.casefold() in words:
                points += 60
            stack.append((level, points))
            heading_score = sum(p for _, p in stack)
            outline.append((heading_score, i, f"{section} {body}"))
            continue
        if not limit:
            score = heading_score + len(terms(body) & words)
            if "<!-- c:" in body or "[insertion " in body or "[deletion " in body:
                score += 2
            chunks.append((score, i, 0, f"[{section} B{i}+0] {body}"))
        else:
            for start in range(0, len(body), 2400):
                part = body[start:start+2400]
                score = heading_score + len(terms(part) & words)
                if "<!-- c:" in part or "[insertion " in part or "[deletion " in part:
                    score += 2
                chunks.append((score, i, start, f"[{section} B{i}+{start}] {part}"))

    def select(items, budget):
        if not limit:
            return items
        selected = []
        for item in sorted(items, key=lambda x: -x[0]):
            cost = len(item[-1]) + 2
            if cost <= budget:
                selected.append(item)
                budget -= cost
        return sorted(selected, key=lambda x: x[1:-1])

    headings = select(outline, limit // 4)
    index = "\n".join(h[-1] for h in headings)
    available = max(0, limit - len(index) - 180) if limit else 0
    threads = [c for c in payload.get("comments", []) if c.get("id")] if include_comments else []
    picked = select(chunks, available * (2 if threads else 3) // 3)
    body = "\n\n".join(c[-1] for c in picked)
    anchors = set(re.findall(r"<!-- c:([^ ]+) -->", index + "\n" + body))
    def rank(c):
        return (str(c["id"]) in anchors, len(terms(str(c)) & words))
    chosen = []
    room = available - len(body)
    for c in sorted(threads, key=rank, reverse=True):
        item = dict(c, quote="") if str(c["id"]) in anchors else c
        cost = len(format_comments_for_ai([item], instructions=not reference and not chosen)) + 1
        if not limit or room >= cost:
            chosen.append(item)
            room -= cost
    comments = format_comments_for_ai(chosen, instructions=not reference)
    coverage = (f"Headings {len(headings)}/{len(outline)}, text chunks {len(picked)}/{len(chunks)}, "
                f"threads {len(chosen)}/{len(threads)}. "
                + ("Deletions are proposed removals." if revisions else "Current text only."))
    if len(headings)+len(picked)+len(chosen) < len(outline)+len(chunks)+len(threads):
        coverage += " Partial context. Flag missing evidence."
    return "\n".join(filter(None, (coverage, index, body, comments)))
