"""Publish the reviewed document as reflowable EPUB 3 or a self-contained reading page."""
import base64
from datetime import datetime, timezone
from html import escape
from io import BytesIO
import math
import re
from urllib.parse import unquote, urlsplit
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
.doc-toc{margin:1em 0;padding:.75em 1em;border:1px solid #bbc6da;border-radius:4px}.doc-toc h2{margin-top:0}
.footnotes{margin-top:2em;font-size:.9em}
"""

TAGS = dict(paragraph="p", bulletList="ul", orderedList="ol", taskList="ul", listItem="li",
            taskItem="li", blockquote="blockquote", codeBlock="pre", table="table",
            tableRow="tr", tableHeader="th", tableCell="td", caption="p")
MARKS = dict(bold="strong", italic="em", underline="u", strike="s", code="code",
             superscript="sup", subscript="sub", highlight="mark")
HEADER = '<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops"'

_SHAPE_DEFAULT_SIZES = {
    "hline": (480, 18),
    "vline": (20, 140),
    "arrow": (240, 24),
    "rect": (260, 90),
    "roundRect": (260, 90),
    "ellipse": (140, 100),
}


def _render_shape_svg(attrs: dict) -> str:
    """Render a TipTap ``shapeBlock`` node's attributes to an inline SVG element."""
    raw_type = str((attrs or {}).get("shapeType") or "hline")
    shape_type = raw_type if raw_type in _SHAPE_DEFAULT_SIZES else "hline"
    def_w, def_h = _SHAPE_DEFAULT_SIZES[shape_type]

    try:
        raw_w = float((attrs or {}).get("width") or def_w)
        w = max(16, min(1200, round(raw_w))) if math.isfinite(raw_w) and raw_w > 0 else def_w
    except (TypeError, ValueError):
        w = def_w

    try:
        raw_h = float((attrs or {}).get("height") or def_h)
        h = max(12, min(900, round(raw_h))) if math.isfinite(raw_h) and raw_h > 0 else def_h
    except (TypeError, ValueError):
        h = def_h

    try:
        raw_sw = float((attrs or {}).get("strokeWidth") or 2)
        sw = max(1, min(12, round(raw_sw))) if math.isfinite(raw_sw) else 2
    except (TypeError, ValueError):
        sw = 2

    stroke_style = str((attrs or {}).get("strokeStyle") or "solid")
    if stroke_style not in ("solid", "dashed", "dotted", "double"):
        stroke_style = "solid"

    stroke = str((attrs or {}).get("strokeColor") or "").strip() or "currentColor"
    fill = str((attrs or {}).get("fillColor") or "").strip() or "none"
    try:
        rot = int(round(float((attrs or {}).get("rotation") or 0))) % 360
    except (TypeError, ValueError):
        rot = 0
    label = str((attrs or {}).get("label") or "")

    if rot == 0:
        rot_w, rot_h = w, h
    else:
        rad = math.radians(rot)
        rot_w = max(16, math.ceil(abs(w * math.cos(rad)) + abs(h * math.sin(rad))))
        rot_h = max(12, math.ceil(abs(w * math.sin(rad)) + abs(h * math.cos(rad))))

    dash = ""
    if stroke_style == "dashed":
        dash = f"{max(4, sw * 4)} {max(3, sw * 2.4):g}"
    elif stroke_style == "dotted":
        dash = f"{max(1.5, sw):g} {max(3, sw * 2.2):g}"

    dash_attr = f' stroke-dasharray="{dash}"' if dash else ""
    linecap = "round" if stroke_style == "dotted" else "butt"
    s_esc = escape(stroke, quote=True)
    f_esc = escape(fill, quote=True)

    shapes: list[str] = []
    if shape_type == "hline":
        mid_y = h / 2.0
        if stroke_style == "double":
            sep = max(2.0, sw + 1.5)
            d_sw = max(1.0, sw * 0.75)
            shapes.append(
                f'<line x1="0" y1="{mid_y - sep / 2:.2f}" x2="{w}" y2="{mid_y - sep / 2:.2f}" '
                f'stroke="{s_esc}" stroke-width="{d_sw:g}"/>'
            )
            shapes.append(
                f'<line x1="0" y1="{mid_y + sep / 2:.2f}" x2="{w}" y2="{mid_y + sep / 2:.2f}" '
                f'stroke="{s_esc}" stroke-width="{d_sw:g}"/>'
            )
        else:
            shapes.append(
                f'<line x1="0" y1="{mid_y:.2f}" x2="{w}" y2="{mid_y:.2f}" '
                f'stroke="{s_esc}" stroke-width="{sw}" stroke-linecap="{linecap}"{dash_attr}/>'
            )
    elif shape_type == "vline":
        mid_x = w / 2.0
        if stroke_style == "double":
            sep = max(2.0, sw + 1.5)
            d_sw = max(1.0, sw * 0.75)
            shapes.append(
                f'<line x1="{mid_x - sep / 2:.2f}" y1="0" x2="{mid_x - sep / 2:.2f}" y2="{h}" '
                f'stroke="{s_esc}" stroke-width="{d_sw:g}"/>'
            )
            shapes.append(
                f'<line x1="{mid_x + sep / 2:.2f}" y1="0" x2="{mid_x + sep / 2:.2f}" y2="{h}" '
                f'stroke="{s_esc}" stroke-width="{d_sw:g}"/>'
            )
        else:
            shapes.append(
                f'<line x1="{mid_x:.2f}" y1="0" x2="{mid_x:.2f}" y2="{h}" '
                f'stroke="{s_esc}" stroke-width="{sw}" stroke-linecap="{linecap}"{dash_attr}/>'
            )
    elif shape_type == "arrow":
        mid_y = h / 2.0
        head_len = min(w * 0.4, max(9.0, sw * 4.5))
        head_half_h = min(h * 0.45, max(5.0, sw * 2.5))
        x_end = max(4.0, w - head_len)
        shapes.append(
            f'<line x1="0" y1="{mid_y:.2f}" x2="{x_end:.2f}" y2="{mid_y:.2f}" '
            f'stroke="{s_esc}" stroke-width="{sw}" stroke-linecap="{linecap}"{dash_attr}/>'
        )
        shapes.append(
            f'<polygon points="{w},{mid_y:.2f} {x_end:.2f},{mid_y - head_half_h:.2f} '
            f'{x_end:.2f},{mid_y + head_half_h:.2f}" fill="{s_esc}"/>'
        )
    elif shape_type in ("rect", "roundRect"):
        pad = max(1.0, sw / 2.0 + 1.0)
        inner_w = max(4.0, w - pad * 2.0)
        inner_h = max(4.0, h - pad * 2.0)
        rx = round(min(14.0, min(inner_w, inner_h) * 0.22)) if shape_type == "roundRect" else 0
        rx_attr = f' rx="{rx}" ry="{rx}"' if rx > 0 else ""
        outer_sw = max(1.0, sw * 0.75) if stroke_style == "double" else sw
        shapes.append(
            f'<rect x="{pad:.2f}" y="{pad:.2f}" width="{inner_w:.2f}" height="{inner_h:.2f}" '
            f'fill="{f_esc}" stroke="{s_esc}" stroke-width="{outer_sw:g}"{rx_attr}{dash_attr}/>'
        )
        if stroke_style == "double" and inner_w > 12 and inner_h > 12:
            gap = max(3.0, sw + 2.0)
            i_rx = max(0.0, rx - gap / 2.0) if rx > 0 else 0.0
            i_rx_attr = f' rx="{i_rx:g}" ry="{i_rx:g}"' if i_rx > 0 else ""
            shapes.append(
                f'<rect x="{pad + gap:.2f}" y="{pad + gap:.2f}" '
                f'width="{inner_w - gap * 2:.2f}" height="{inner_h - gap * 2:.2f}" '
                f'fill="none" stroke="{s_esc}" stroke-width="{max(1.0, sw * 0.75):g}"{i_rx_attr}/>'
            )
    else:  # ellipse
        pad = max(1.0, sw / 2.0 + 1.0)
        inner_w = max(4.0, w - pad * 2.0)
        inner_h = max(4.0, h - pad * 2.0)
        outer_sw = max(1.0, sw * 0.75) if stroke_style == "double" else sw
        shapes.append(
            f'<ellipse cx="{w / 2.0:.2f}" cy="{h / 2.0:.2f}" rx="{inner_w / 2.0:.2f}" '
            f'ry="{inner_h / 2.0:.2f}" fill="{f_esc}" stroke="{s_esc}" '
            f'stroke-width="{outer_sw:g}"{dash_attr}/>'
        )
        if stroke_style == "double" and inner_w > 14 and inner_h > 14:
            gap = max(3.0, sw + 2.0)
            shapes.append(
                f'<ellipse cx="{w / 2.0:.2f}" cy="{h / 2.0:.2f}" '
                f'rx="{max(2.0, inner_w / 2.0 - gap):.2f}" '
                f'ry="{max(2.0, inner_h / 2.0 - gap):.2f}" '
                f'fill="none" stroke="{s_esc}" stroke-width="{max(1.0, sw * 0.75):g}"/>'
            )

    if label.strip():
        shapes.append(
            f'<text x="{w / 2.0:.2f}" y="{h / 2.0:.2f}" text-anchor="middle" '
            'dominant-baseline="central" font-family="system-ui,sans-serif" font-size="13" '
            f'fill="{s_esc}">{escape(label)}</text>'
        )

    inner = "".join(shapes)
    if rot != 0:
        inner = (
            f'<g transform="translate({rot_w / 2.0:.2f}, {rot_h / 2.0:.2f}) '
            f'rotate({rot}) translate({-w / 2.0:.2f}, {-h / 2.0:.2f})">{inner}</g>'
        )
    else:
        inner = f"<g>{inner}</g>"

    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{rot_w}" height="{rot_h}" '
        f'viewBox="0 0 {rot_w} {rot_h}" style="max-width:100%;height:auto;">{inner}</svg>'
    )


def publish(payload, path, title, author="", language="en", *, epub=True):
    title = escape(title.strip() or "Untitled")
    author = escape(author.strip())
    if not re.fullmatch(r"[a-zA-Z]{2,8}(-[a-zA-Z0-9]{1,8})*", language):
        raise ValueError("Enter a language code such as en, en-GB or fr.")
    headings, assets, footnotes_list = [], {}, []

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
            match = re.fullmatch(
                r"data:image/(jpeg|jpg|png|gif|webp|bmp|svg\+xml);(base64|utf8),(.+)",
                src,
                flags=re.IGNORECASE | re.DOTALL,
            )
            if not match:
                raise ValueError(
                    "Embed images as JPEG, PNG, GIF, WEBP, BMP, or SVG before publishing."
                )
            if epub:
                subtype, encoding, raw_data = match.groups()
                subtype = subtype.lower()
                encoding = encoding.lower()
                if encoding == "base64":
                    data_bytes = base64.b64decode(re.sub(r"\s+", "", raw_data), validate=True)
                else:
                    svg_text = unquote(raw_data) if ("%" in raw_data and "<" not in raw_data) else raw_data
                    data_bytes = svg_text.encode("utf-8")

                if subtype == "svg+xml":
                    ext, mime = "svg", "image/svg+xml"
                elif subtype in ("jpg", "jpeg"):
                    ext, mime = "jpg", "image/jpeg"
                elif subtype in ("webp", "bmp"):
                    try:
                        from PIL import Image

                        with Image.open(BytesIO(data_bytes)) as im:
                            buf = BytesIO()
                            im.save(buf, format="PNG")
                            data_bytes = buf.getvalue()
                        ext, mime = "png", "image/png"
                    except Exception:
                        ext, mime = subtype, f"image/{subtype}"
                else:
                    ext, mime = subtype, f"image/{subtype}"

                src = f"image{len(assets)}.{ext}"
                assets[src] = (mime, data_bytes)
            return f'<img src="{escape(src)}" alt="{alt}"/>'
        if kind == "shapeBlock":
            align = str(attrs.get("align") or "center").strip().lower()
            if align not in ("left", "center", "right"):
                align = "center"
            return f'<figure style="text-align:{align};margin:1em 0;">{_render_shape_svg(attrs)}</figure>'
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
        if kind == "footnote":
            raw_id = str(attrs.get("id") or f"n{len(footnotes_list) + 1}")
            safe_id = re.sub(r"[^A-Za-z0-9_-]", "-", raw_id) or f"n{len(footnotes_list) + 1}"
            num = attrs.get("number")
            if num in (None, ""):
                num = len(footnotes_list) + 1
            note_text = str(attrs.get("text") or "")
            note_kind = str(attrs.get("kind") or "footnote")
            footnotes_list.append((safe_id, num, note_text, note_kind))
            return f'<sup><a href="#fn-{safe_id}" id="fnref-{safe_id}">[{escape(str(num))}]</a></sup>'
        if kind == "tocBlock":
            toc_title = escape(str(attrs.get("title") or "Table of Contents").strip() or "Table of Contents")
            raw_entries = attrs.get("entries") or []
            entry_items = []
            for entry in raw_entries:
                if not isinstance(entry, dict):
                    continue
                etext = escape(str(entry.get("text") or "").strip())
                if not etext:
                    continue
                try:
                    lvl = max(1, min(6, int(entry.get("level") or 1)))
                except (TypeError, ValueError):
                    lvl = 1
                indent_attr = f' style="margin-left:{(lvl - 1) * 1.2:.1f}em"' if lvl > 1 else ""
                entry_items.append(f'<li data-level="{lvl}"{indent_attr}>{etext}</li>')
            return f'<div class="doc-toc"><h2>{toc_title}</h2><ol>{"".join(entry_items)}</ol></div>'
        body = "".join(render(child) for child in node.get("content", []))
        if kind == "doc":
            return body
        if kind == "heading":
            level = min(6, max(1, int(attrs.get("level") or 1)))
            anchor = f"heading-{len(headings) + 1}"
            label = re.sub("<[^>]+>", "", body).strip() or "Section"
            headings.append((anchor, label))
            return f'<h{level} id="{anchor}">{body}</h{level}>'
        if kind == "caption":
            lbl = str(attrs.get("label") or "").strip()
            num = attrs.get("number")
            if lbl and num not in (None, ""):
                prefix = f"<strong>{escape(lbl)} {escape(str(num))}: </strong>"
            elif lbl:
                prefix = f"<strong>{escape(lbl)}: </strong>"
            else:
                prefix = ""
            return f"<p>{prefix}{body}</p>"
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
    if footnotes_list:
        fn_items = "".join(
            f'<li id="fn-{safe_id}" value="{escape(str(num), quote=True)}" data-kind="{escape(note_kind, quote=True)}">'
            f'{escape(note_text)} <a href="#fnref-{safe_id}" aria-label="Back to reference">↩</a></li>'
            for safe_id, num, note_text, note_kind in footnotes_list
        )
        content += f'<section class="footnotes"><hr/><ol>{fn_items}</ol></section>'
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
