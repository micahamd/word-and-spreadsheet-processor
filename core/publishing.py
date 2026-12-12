"""Publish the reviewed document as reflowable EPUB 3 or a self-contained reading page."""
import base64
from datetime import datetime, timezone
from html import escape
import re
from urllib.parse import urlsplit
from uuid import uuid4
from zipfile import ZipFile, ZIP_DEFLATED, ZIP_STORED

CSS = """
body{font:1.1em/1.65 Georgia,serif;max-width:42em;margin:auto;padding:2em 6%}
h1,h2,h3,h4,h5,h6,nav{font-family:system-ui,sans-serif;line-height:1.3}
h1,h2,h3{break-after:avoid;margin-top:1.6em}
a{color:#375dba;text-underline-offset:.18em}
nav{padding:1em 0 1.5em;border-bottom:1px solid #bbc6da;break-after:page}
nav li{padding:.25em 0} blockquote{margin-left:0;padding-left:1em;border-left:3px solid #8496bb}
table{border-collapse:collapse;max-width:100%}th,td{padding:.4em;border:1px solid #a5afc2}
img{max-width:100%;height:auto}pre{white-space:pre-wrap}.break{break-before:page}
"""

TAGS = dict(paragraph="p", bulletList="ul", orderedList="ol", taskList="ul", listItem="li",
            taskItem="li", blockquote="blockquote", codeBlock="pre", table="table",
            tableRow="tr", tableHeader="th", tableCell="td", caption="p")
MARKS = dict(bold="strong", italic="em", underline="u", strike="s", code="code",
             superscript="sup", subscript="sub", highlight="mark")
HEADER = '<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops"'


def publish(payload, path, title, author="", language="en", *, epub=True):
    title = escape(title.strip() or "Untitled")
    author = escape(author.strip())
    if not re.fullmatch(r"[a-zA-Z]{2,8}(-[a-zA-Z0-9]{1,8})*", language):
        raise ValueError("Enter a language code such as en, en-GB or fr.")
    headings, assets = [], {}

    def render(node):
        kind = node.get("type")
        attrs = node.get("attrs") or {}
        marks = node.get("marks") or []
        if any(mark["type"] == "deletion" for mark in marks):
            return ""
        if kind == "text":
            text = escape(node["text"])
            for mark in marks:
                name = mark["type"]
                if name in MARKS:
                    tag = MARKS[name]
                    text = f"<{tag}>{text}</{tag}>"
                elif name == "link":
                    href = (mark.get("attrs") or {}).get("href") or ""
                    if urlsplit(href).scheme in ("https", "http", "mailto"):
                        text = f'<a href="{escape(href)}">{text}</a>'
            return text
        if kind == "image":
            src = attrs.get("src") or ""
            alt = escape(attrs.get("alt") or "")
            match = re.fullmatch(r"data:image/(jpeg|png|gif);base64,(.+)", src)
            if not match:
                raise ValueError("Embed images as JPEG, PNG or GIF before publishing.")
            if epub:
                ext, data = match.groups()
                src = f"image{len(assets)}.{ext}"
                assets[src] = ("image/" + ext, base64.b64decode(data, validate=True))
            return f'<img src="{escape(src)}" alt="{alt}"/>'
        if kind in ("sectionBreak", "pageBreak"):
            return '<div class="break"></div>'
        if kind == "hardBreak":
            return "<br/>"
        if kind == "horizontalRule":
            return "<hr/>"
        if kind in ("mathInline", "mathBlock"):
            formula = escape(attrs.get("latex") or "")
            return f"<code>{formula}</code>" if kind == "mathInline" else f"<pre>{formula}</pre>"
        if kind == "crossRef":
            return escape(attrs.get("display") or attrs.get("label") or attrs.get("targetId") or "")
        body = "".join(render(child) for child in node.get("content", []))
        if kind == "doc":
            return body
        if kind == "heading":
            level = min(6, max(1, int(attrs.get("level", 1))))
            anchor = f"heading-{len(headings) + 1}"
            label = re.sub("<[^>]+>", "", body).strip() or "Section"
            headings.append((anchor, label))
            return f'<h{level} id="{anchor}">{body}</h{level}>'
        if kind not in TAGS:
            raise ValueError(f"Unsupported publication element ({kind}). Use PDF to preserve this layout.")
        tag = TAGS[kind]
        extra = ""
        if kind in ("tableCell", "tableHeader"):
            for key in ("rowspan", "colspan"):
                count = int(attrs.get(key) or 1)
                if count > 1:
                    extra += f' {key}="{count}"'
        if kind == "orderedList":
            extra = f' start="{int(attrs.get("start") or 1)}"'
        if kind == "taskItem":
            body = ("☑ " if attrs.get("checked") else "☐ ") + body
        return f"<{tag}{extra}>{body}</{tag}>"

    content = render(payload["doc"])
    links = "".join(f'<li><a href="#{anchor}">{label}</a></li>'
                    for anchor, label in headings or [("start", title)])
    byline = f"<p>{author}</p>" if author else ""
    html = (f'<!DOCTYPE html>{HEADER} lang="{language}" xml:lang="{language}">'
            f'<head><meta charset="utf-8"/><title>{title}</title><style>{CSS}</style></head>'
            f'<body><header><h1>{title}</h1>{byline}</header>'
            f'<nav epub:type="toc"><h2>Contents</h2><ol>{links}</ol></nav>'
            f'<main id="start">{content}</main></body></html>')
    if not epub:
        with open(path, "w", encoding="utf-8") as file:
            file.write(html)
        return
    modified = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    creator = f"<dc:creator>{author}</dc:creator>" if author else ""
    manifest = "".join(f'<item id="img{i}" href="{name}" media-type="{mime}"/>'
                       for i, (name, (mime, _)) in enumerate(assets.items()))
    package = f"""<package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="uid">
    <metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
    <dc:identifier id="uid">urn:uuid:{uuid4()}</dc:identifier><dc:title>{title}</dc:title>
    <dc:language>{language}</dc:language>{creator}<meta property="dcterms:modified">{modified}</meta>
    </metadata><manifest><item id="book" href="book.xhtml" media-type="application/xhtml+xml" properties="nav"/>
    {manifest}</manifest><spine><itemref idref="book"/></spine></package>"""
    with ZipFile(path, "w", compression=ZIP_DEFLATED) as book:
        book.writestr("mimetype", "application/epub+zip", compress_type=ZIP_STORED)
        book.writestr("META-INF/container.xml",
                      '<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container" version="1.0">'
                      '<rootfiles><rootfile full-path="package.opf" media-type="application/oebps-package+xml"/>'
                      '</rootfiles></container>')
        book.writestr("package.opf", package)
        book.writestr("book.xhtml", html)
        for name, (_, data) in assets.items():
            book.writestr(name, data)
