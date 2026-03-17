"""Core XERFI rebranding engine — strict mode."""
from __future__ import annotations

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

from .brand import (
    C, FONT_TITLE, FONT_BODY,
    LOGO_W, LOGO_H, LOGO_MARGIN, SLIDE_W, SLIDE_H,
    closest_brand_fill, closest_brand_text,
)

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _is_title_placeholder(shape) -> bool:
    try:
        ph = shape.placeholder_format
        if ph is None:
            return False
        from pptx.enum.shapes import PP_PLACEHOLDER as PH
        return ph.type in (PH.TITLE, PH.CENTER_TITLE)
    except Exception:
        return False


def _set_solid_fill_xml(parent_el, hex6: str):
    """Set a solid fill on a spPr element via raw XML (for charts)."""
    ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    # Remove existing fill children
    for tag in ("a:solidFill", "a:gradFill", "a:pattFill", "a:blipFill", "a:noFill"):
        for el in parent_el.findall(qn(tag)):
            parent_el.remove(el)
    solid = etree.SubElement(parent_el, qn("a:solidFill"))
    srgb = etree.SubElement(solid, qn("a:srgbClr"))
    srgb.set("val", hex6.upper())


def _resolve_theme_color(shape) -> RGBColor | None:
    """Try to resolve a theme color to an approximate RGB."""
    try:
        fc = shape.fill.fore_color
        if fc.type is None:
            return None
        from pptx.enum.dml import MSO_COLOR_TYPE
        if fc.type.name == "THEME":
            # Map common theme colors to XERFI equivalents
            tc = fc.theme_color
            _theme_map = {
                MSO_THEME_COLOR.ACCENT_1: C["bleu_vif"],
                MSO_THEME_COLOR.ACCENT_2: C["turquoise_clair"],
                MSO_THEME_COLOR.ACCENT_3: C["vert_bleu_doux"],
                MSO_THEME_COLOR.ACCENT_4: C["jaune"],
                MSO_THEME_COLOR.ACCENT_5: C["orange"],
                MSO_THEME_COLOR.ACCENT_6: C["bleu_lagon"],
                MSO_THEME_COLOR.DARK_1:   C["bleu_profond"],
                MSO_THEME_COLOR.DARK_2:   C["bleu_profond"],
                MSO_THEME_COLOR.LIGHT_1:  C["blanc"],
                MSO_THEME_COLOR.LIGHT_2:  C["blanc"],
            }
            return _theme_map.get(tc, C["bleu_profond"])
    except Exception:
        pass
    return None


# ---------------------------------------------------------------------------
# Fill rebranding
# ---------------------------------------------------------------------------

def _rebrand_fill(shape):
    try:
        fill = shape.fill
        ftype = fill.type
        if ftype is None:
            return

        from pptx.enum.dml import MSO_FILL_TYPE as FT
        if ftype.name == "SOLID":
            try:
                orig = fill.fore_color.rgb
                new_c = closest_brand_fill(orig[0], orig[1], orig[2])
            except Exception:
                new_c = _resolve_theme_color(shape) or C["bleu_profond"]
            # Force via XML to override inherited fills
            spPr = shape._element.find(qn("p:spPr"))
            if spPr is None:
                spPr = shape._element.find(qn("p:grpSpPr"))
            if spPr is not None:
                _set_solid_fill_xml(spPr, str(new_c))
            else:
                try:
                    fill.fore_color.rgb = new_c
                except Exception:
                    pass

        elif ftype.name == "GRADIENT":
            try:
                for stop in fill.gradient_stops:
                    orig = stop.color.rgb
                    stop.color.rgb = closest_brand_fill(orig[0], orig[1], orig[2])
            except Exception:
                # Fallback: set as solid bleu vif
                try:
                    fill.solid()
                    fill.fore_color.rgb = C["bleu_vif"]
                except Exception:
                    pass

        # PICTURE / BACKGROUND fills are preserved (title slide photos)

    except Exception:
        pass


def _rebrand_line(shape):
    try:
        line = shape.line
        if line.color and line.color.type is not None:
            try:
                orig = line.color.rgb
                line.color.rgb = closest_brand_fill(orig[0], orig[1], orig[2])
            except Exception:
                pass
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Text rebranding
# ---------------------------------------------------------------------------

def _rebrand_text_frame(tf, is_title: bool = False):
    try:
        for para in tf.paragraphs:
            for run in para.runs:
                # Font family
                try:
                    run.font.name = FONT_TITLE if is_title else FONT_BODY
                    if is_title:
                        run.font.bold = True
                except Exception:
                    pass
                # Font color — only explicit RGB or theme colors
                try:
                    from pptx.enum.dml import MSO_COLOR_TYPE
                    ct = run.font.color.type
                    if ct is not None:
                        if ct.name == "RGB":
                            orig = run.font.color.rgb
                            run.font.color.rgb = closest_brand_text(orig[0], orig[1], orig[2])
                        elif ct.name == "THEME":
                            run.font.color.rgb = C["bleu_profond"] if not is_title else C["blanc"]
                except Exception:
                    pass
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Chart rebranding
# ---------------------------------------------------------------------------

def _rebrand_chart(chart):
    try:
        from .brand import CHART_COLORS
        for i, series in enumerate(chart.series):
            color = CHART_COLORS[i % len(CHART_COLORS)]
            hex6 = str(color)  # RGBColor.__str__ gives 'RRGGBB'
            try:
                spPr = series._element.find(qn("c:spPr"))
                if spPr is None:
                    spPr = etree.SubElement(series._element, qn("c:spPr"))
                _set_solid_fill_xml(spPr, hex6)
            except Exception:
                pass
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Table rebranding
# ---------------------------------------------------------------------------

def _rebrand_table(table):
    try:
        for row in table.rows:
            for cell in row.cells:
                try:
                    fill = cell.fill
                    if fill.type is not None and fill.type.name == "SOLID":
                        orig = fill.fore_color.rgb
                        fill.fore_color.rgb = closest_brand_fill(orig[0], orig[1], orig[2])
                except Exception:
                    pass
                _rebrand_text_frame(cell.text_frame)
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Shape dispatch
# ---------------------------------------------------------------------------

def _rebrand_shape(shape):
    try:
        stype = shape.shape_type
    except Exception:
        return

    # Recurse into groups
    if stype == MSO_SHAPE_TYPE.GROUP:
        try:
            for s in shape.shapes:
                _rebrand_shape(s)
        except Exception:
            pass
        return

    _rebrand_fill(shape)
    _rebrand_line(shape)

    if shape.has_text_frame:
        _rebrand_text_frame(shape.text_frame, _is_title_placeholder(shape))

    if shape.has_chart:
        _rebrand_chart(shape.chart)

    if shape.has_table:
        _rebrand_table(shape.table)


# ---------------------------------------------------------------------------
# Background
# ---------------------------------------------------------------------------

def _rebrand_background(slide):
    try:
        fill = slide.background.fill
        if fill.type is None:
            return
        if fill.type.name == "SOLID":
            orig = fill.fore_color.rgb
            fill.fore_color.rgb = closest_brand_fill(orig[0], orig[1], orig[2])
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Logo placement
# ---------------------------------------------------------------------------

def _remove_existing_logo(slide):
    to_remove = []
    for shape in slide.shapes:
        if getattr(shape, "name", "") == "XERFI_LOGO":
            to_remove.append(shape)
    for shape in to_remove:
        sp = shape._element
        sp.getparent().remove(sp)


def _add_logo(slide, slide_height: int):
    _remove_existing_logo(slide)

    left = LOGO_MARGIN
    top  = slide_height - LOGO_H - LOGO_MARGIN

    # Outer black rectangle
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        left, top, LOGO_W, LOGO_H
    )
    shape.name = "XERFI_LOGO"
    shape.fill.solid()
    shape.fill.fore_color.rgb = C["noir"]
    shape.line.fill.background()  # no border

    tf = shape.text_frame
    tf.word_wrap = False
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.02)

    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER

    run = para.add_run()
    run.text = "XE\u200bRFI"  # Zero-width space to help layout
    run.font.name = FONT_TITLE
    run.font.bold = True
    run.font.size = Pt(16)
    run.font.color.rgb = C["turquoise_clair"]

    # Two-line version: XE / RFI
    tf.clear()
    para1 = tf.paragraphs[0]
    para1.alignment = PP_ALIGN.CENTER
    r1 = para1.add_run()
    r1.text = "XE"
    r1.font.name = FONT_TITLE
    r1.font.bold = True
    r1.font.size = Pt(13)
    r1.font.color.rgb = C["turquoise_clair"]

    para2 = tf.add_paragraph()
    para2.alignment = PP_ALIGN.CENTER
    r2 = para2.add_run()
    r2.text = "RFI"
    r2.font.name = FONT_TITLE
    r2.font.bold = True
    r2.font.size = Pt(13)
    r2.font.color.rgb = C["turquoise_clair"]


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def rebrand_presentation(prs: Presentation) -> Presentation:
    """Rebrand all slides in place and return the presentation."""
    slide_height = prs.slide_height

    for slide in prs.slides:
        _rebrand_background(slide)
        for shape in slide.shapes:
            _rebrand_shape(shape)
        _add_logo(slide, slide_height)

    return prs
