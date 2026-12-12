"""PDF post-processing utilities for multi-section merging and header/footer stamping."""

from __future__ import annotations

import os
from pathlib import Path
import tempfile
from typing import Any, Dict, List, Optional, Tuple

import pymupdf as fitz


# Muted slate (#475569) for headers/footers and light slate (#cbd5e1) for hairline rule
_HEADER_FOOTER_COLOR: Tuple[float, float, float] = (0x47 / 255.0, 0x55 / 255.0, 0x69 / 255.0)
_HAIRLINE_COLOR: Tuple[float, float, float] = (0xCB / 255.0, 0xD5 / 255.0, 0xE1 / 255.0)

_MARGIN_PRESET_PT: Dict[str, float] = {
    "narrow": 36.0,
    "moderate": 54.0,
    "normal": 72.0,
    "wide": 108.0,
}

_DEFAULT_MARGIN_PT = 54.0
_FONT_NAME = "helv"
_FONT_SIZE = 9.0
_UNICODE_FONT_CANDIDATES = (
    r"C:\Windows\Fonts\segoeui.ttf",
    r"C:\Windows\Fonts\calibri.ttf",
    r"C:\Windows\Fonts\arial.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
    "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
)
_CACHED_TTF_PATH: Optional[str] = None
_CACHED_FITZ_FONT: Optional[Any] = None


def _resolve_pdf_font() -> Tuple[str, Optional[str], Optional[Any]]:
    """Resolve an available Unicode TTF font for PyMuPDF stamping, falling back to 'helv'."""
    global _CACHED_TTF_PATH, _CACHED_FITZ_FONT
    if _CACHED_TTF_PATH is not None and _CACHED_FITZ_FONT is not None:
        return "unicode_ttf", _CACHED_TTF_PATH, _CACHED_FITZ_FONT
    for cand in _UNICODE_FONT_CANDIDATES:
        if os.path.isfile(cand):
            try:
                fnt = fitz.Font(fontfile=cand)
                _CACHED_TTF_PATH = cand
                _CACHED_FITZ_FONT = fnt
                return "unicode_ttf", cand, fnt
            except Exception:
                continue
    return _FONT_NAME, None, None


def _measure_text_width(text: str, fontname: str, font_obj: Optional[Any]) -> float:
    if font_obj is not None:
        return float(font_obj.text_length(text, fontsize=_FONT_SIZE))
    return float(fitz.get_text_length(text, fontname=fontname, fontsize=_FONT_SIZE))


def _fit_text(text: str, max_width: float, fontname: str = _FONT_NAME, font_obj: Optional[Any] = None) -> str:
    """Truncate text with ellipsis if its rendered width exceeds max_width."""
    if not text or max_width <= 8.0:
        return ""
    if _measure_text_width(text, fontname, font_obj) <= max_width:
        return text
    ellipsis = "..."
    trimmed = text
    while trimmed:
        candidate = trimmed + ellipsis
        if _measure_text_width(candidate, fontname, font_obj) <= max_width:
            return candidate
        trimmed = trimmed[:-1]
    return ""
def _resolve_horizontal_margins(page_setup: Dict[str, Any], page_width: float) -> Tuple[float, float]:
    """Return clamped (left_pt, right_pt) margins from page_setup."""
    preset_raw = str(page_setup.get("margin") or "").strip().lower()
    preset_pt = _MARGIN_PRESET_PT.get(preset_raw, _DEFAULT_MARGIN_PT)

    def _parse_margin_in(key: str, fallback: float) -> float:
        val = page_setup.get(key)
        if val is None or val == "":
            return fallback
        try:
            pts = float(val) * 72.0
            return pts if pts >= 0.0 else fallback
        except (TypeError, ValueError):
            return fallback

    left_pt = _parse_margin_in("margin_left_in", preset_pt)
    right_pt = _parse_margin_in("margin_right_in", preset_pt)

    # Guard against degenerate margins on small pages
    max_side = max(18.0, page_width * 0.35)
    left_pt = max(18.0, min(left_pt, max_side))
    right_pt = max(18.0, min(right_pt, max_side))
    return left_pt, right_pt


def _atomic_save_pdf(doc: fitz.Document, target_path: Path) -> None:
    """Write a PyMuPDF document atomically via a temporary file and os.replace."""
    target_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_path = tempfile.mkstemp(
        dir=str(target_path.parent),
        prefix=".pdf_export_",
        suffix=".pdf",
    )
    os.close(fd)
    try:
        doc.save(tmp_path, garbage=3, deflate=True)
        doc.close()
        os.replace(tmp_path, str(target_path))
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        try:
            if os.path.exists(tmp_path):
                os.unlink(tmp_path)
        except Exception:
            pass
        raise


def stamp_pdf_headers_footers(
    pdf_path: str,
    page_setup: dict,
    output_path: Optional[str] = None,
) -> bool:
    """Stamp headers, footers, and page numbers onto an existing PDF atomically."""
    if not pdf_path or not os.path.isfile(pdf_path):
        return False

    setup = page_setup if isinstance(page_setup, dict) else {}
    header_text = str(setup.get("header_text") or "").strip()
    footer_text = str(setup.get("footer_text") or "").strip()
    show_page_numbers = bool(setup.get("show_page_numbers", True))
    different_first_page = bool(setup.get("different_first_page", False))
    target = Path(output_path) if output_path else Path(pdf_path)

    doc: Optional[fitz.Document] = None
    try:
        doc = fitz.open(pdf_path)
        total_pages = doc.page_count
        if total_pages == 0:
            doc.close()
            return False

        fontname, fontfile, font_obj = _resolve_pdf_font()
        text_font_kw: Dict[str, Any] = (
            {"fontname": fontname, "fontfile": fontfile} if fontfile else {"fontname": fontname}
        )

        for idx in range(total_pages):
            if different_first_page and idx == 0:
                continue

            page = doc[idx]
            rect = page.rect
            page_w = float(rect.width)
            page_h = float(rect.height)
            left_pt, right_pt = _resolve_horizontal_margins(setup, page_w)
            avail_w = max(0.0, page_w - left_pt - right_pt)

            if header_text and page_h > 60.0:
                fitted_hdr = _fit_text(header_text, avail_w, fontname=fontname, font_obj=font_obj)
                if fitted_hdr:
                    page.insert_text(
                        fitz.Point(left_pt, 28.0),
                        fitted_hdr,
                        fontsize=_FONT_SIZE,
                        color=_HEADER_FOOTER_COLOR,
                        **text_font_kw,
                    )
                    page.draw_line(
                        fitz.Point(left_pt, 33.0),
                        fitz.Point(page_w - right_pt, 33.0),
                        color=_HAIRLINE_COLOR,
                        width=0.5,
                    )

            if (footer_text or show_page_numbers) and page_h > 60.0:
                footer_y = page_h - 24.0
                footer_max_w = avail_w

                if show_page_numbers:
                    page_num_str = f"Page {idx + 1} of {total_pages}"
                    num_w = _measure_text_width(page_num_str, fontname, font_obj)
                    num_x = max(left_pt, page_w - right_pt - num_w)
                    page.insert_text(
                        fitz.Point(num_x, footer_y),
                        page_num_str,
                        fontsize=_FONT_SIZE,
                        color=_HEADER_FOOTER_COLOR,
                        **text_font_kw,
                    )
                    footer_max_w = max(0.0, num_x - left_pt - 12.0)

                if footer_text:
                    fitted_ftr = _fit_text(footer_text, footer_max_w, fontname=fontname, font_obj=font_obj)
                    if fitted_ftr:
                        page.insert_text(
                            fitz.Point(left_pt, footer_y),
                            fitted_ftr,
                            fontsize=_FONT_SIZE,
                            color=_HEADER_FOOTER_COLOR,
                            **text_font_kw,
                        )

        _atomic_save_pdf(doc, target)
        return True
    except Exception:
        if doc is not None:
            try:
                doc.close()
            except Exception:
                pass
        return False


def merge_section_pdfs(
    pdf_paths: List[str],
    output_path: str,
    page_setup: dict,
) -> bool:
    """Merge multiple section PDFs preserving per-section geometry and stamp continuous headers/footers."""
    if not output_path or not pdf_paths:
        return False

    valid_paths = [p for p in pdf_paths if p and os.path.isfile(p) and os.path.getsize(p) > 0]
    if not valid_paths:
        return False

    merged: Optional[fitz.Document] = None
    try:
        merged = fitz.open()
        for src_path in valid_paths:
            with fitz.open(src_path) as src_doc:
                if src_doc.page_count > 0:
                    merged.insert_pdf(src_doc)

        if merged.page_count == 0:
            merged.close()
            return False

        _atomic_save_pdf(merged, Path(output_path))
        merged = None
        return stamp_pdf_headers_footers(output_path, page_setup)
    except Exception:
        if merged is not None:
            try:
                merged.close()
            except Exception:
                pass
        return False
