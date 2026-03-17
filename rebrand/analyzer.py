"""Heuristic slide-type classifier (used by masterdeck, not by rebrander)."""
from __future__ import annotations
import re
from enum import Enum

from pptx.enum.shapes import PP_PLACEHOLDER


class SlideType(Enum):
    TITLE          = "title"
    SECTION        = "section"
    SOMMAIRE       = "sommaire"
    TEXT           = "text"
    SPLIT          = "split"
    CARDS          = "cards"
    DATA_CHART     = "data_chart"
    DATA_INFOGRAPH = "data_infographic"
    CONTACT        = "contact"
    UNKNOWN        = "unknown"


def _has_chart(slide) -> bool:
    for shape in slide.shapes:
        if shape.has_chart:
            return True
        if shape.shape_type == 6:  # GROUP
            try:
                for s in shape.shapes:
                    if s.has_chart:
                        return True
            except Exception:
                pass
    return False


def _text_content(slide) -> str:
    parts = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            parts.append(shape.text_frame.text.lower())
    return " ".join(parts)


def _count_shapes(slide) -> int:
    return len(slide.shapes)


def _has_placeholder_type(slide, ph_type) -> bool:
    for shape in slide.shapes:
        try:
            ph = shape.placeholder_format
            if ph and ph.type == ph_type:
                return True
        except Exception:
            pass
    return False


def classify_slide(slide, slide_index: int) -> SlideType:
    """Return the most likely SlideType for a given slide."""

    text = _text_content(slide)

    # --- Title slide ---
    if slide_index == 0:
        return SlideType.TITLE
    if _has_placeholder_type(slide, PP_PLACEHOLDER.CENTER_TITLE):
        return SlideType.TITLE

    # --- Contact / closing slide ---
    if any(w in text for w in ("contact", "votre contact", "merci", "thank you")):
        return SlideType.CONTACT

    # --- Sommaire ---
    if any(w in text for w in ("sommaire", "agenda", "plan", "table des matières")):
        return SlideType.SOMMAIRE

    # --- Section divider (large single number + short title) ---
    if re.search(r'\b0[1-9]\b', text) and _count_shapes(slide) < 8:
        non_photo_shapes = [
            s for s in slide.shapes
            if s.has_text_frame or (s.shape_type not in (13, 14))
        ]
        if len(non_photo_shapes) <= 4:
            return SlideType.SECTION

    # --- Data chart ---
    if _has_chart(slide):
        return SlideType.DATA_CHART

    # --- Cards (many shapes in grid pattern) ---
    rect_count = sum(
        1 for s in slide.shapes
        if not s.has_chart and not s.has_text_frame is False
        and s.shape_type == 1  # RECTANGLE
    )
    if rect_count >= 6:
        return SlideType.CARDS

    # --- Split layout (2 large zones side by side) ---
    if _count_shapes(slide) >= 4:
        return SlideType.SPLIT

    # --- Default: text slide ---
    return SlideType.TEXT
