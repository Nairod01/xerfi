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
    CONTENT_MARGIN, CHART_COLORS,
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
# XML-level paragraph font helpers
# ---------------------------------------------------------------------------

def _set_para_default_font(p_elem, font_name: str, bold: bool = False,
                            color: RGBColor | None = None):
    """
    Inject/update <a:defRPr> inside a paragraph's <a:pPr> so that the font
    applies even to runs that carry no explicit rPr (inherited text).
    """
    try:
        pPr = p_elem.find(qn("a:pPr"))
        if pPr is None:
            pPr = etree.Element(qn("a:pPr"))
            p_elem.insert(0, pPr)

        defRPr = pPr.find(qn("a:defRPr"))
        if defRPr is None:
            defRPr = etree.SubElement(pPr, qn("a:defRPr"))

        if bold:
            defRPr.set("b", "1")

        latin = defRPr.find(qn("a:latin"))
        if latin is None:
            latin = etree.SubElement(defRPr, qn("a:latin"))
        latin.set("typeface", font_name)

        if color is not None:
            sf = defRPr.find(qn("a:solidFill"))
            if sf is None:
                sf = etree.SubElement(defRPr, qn("a:solidFill"))
            srgb = sf.find(qn("a:srgbClr"))
            if srgb is None:
                srgb = etree.SubElement(sf, qn("a:srgbClr"))
            srgb.set("val", str(color).upper())
    except Exception:
        pass


def _set_rpr_font(rPr_elem, font_name: str, bold: bool = False,
                  color: RGBColor | None = None):
    """Apply font settings directly on an existing <a:rPr> element."""
    try:
        rPr_elem.set("b", "1" if bold else "0")
        latin = rPr_elem.find(qn("a:latin"))
        if latin is None:
            latin = etree.SubElement(rPr_elem, qn("a:latin"))
        latin.set("typeface", font_name)

        if color is not None:
            sf = rPr_elem.find(qn("a:solidFill"))
            if sf is None:
                sf = etree.SubElement(rPr_elem, qn("a:solidFill"))
            srgb = sf.find(qn("a:srgbClr"))
            if srgb is None:
                srgb = etree.SubElement(sf, qn("a:srgbClr"))
            srgb.set("val", str(color).upper())
    except Exception:
        pass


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
                try:
                    fill.solid()
                    fill.fore_color.rgb = C["bleu_vif"]
                except Exception:
                    pass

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

def _patch_rprs_in_elem(elem, font_name: str, is_title: bool):
    """Patch all <a:rPr> and <a:endParaRPr> elements inside a paragraph."""
    for tag in ("a:rPr", "a:endParaRPr"):
        for rPr in elem.iter(qn(tag)):
            try:
                latin = rPr.find(qn("a:latin"))
                if latin is None:
                    latin = etree.SubElement(rPr, qn("a:latin"))
                latin.set("typeface", font_name)
                if is_title:
                    rPr.set("b", "1")
            except Exception:
                pass


def _rebrand_text_frame(tf, is_title: bool = False):
    font_name = FONT_TITLE if is_title else FONT_BODY
    try:
        # ── 0. Patch txBody-level listStyle defPPr/defRPr ────────────────────
        try:
            txBody = tf._txBody
            for lstStyle in txBody.iter(qn("a:lstStyle")):
                for defPPr in lstStyle.iter(qn("a:defPPr")):
                    _set_para_default_font(defPPr, font_name, bold=is_title)
        except Exception:
            pass

        for para in tf.paragraphs:
            # ── 1. Force font at paragraph default-run-props level ──────────
            _set_para_default_font(para._p, font_name, bold=is_title)

            # ── 2. Force font on every explicit run ──────────────────────────
            for run in para.runs:
                try:
                    run.font.name = font_name
                    if is_title:
                        run.font.bold = True
                except Exception:
                    pass

                # Remap explicit text colors
                try:
                    from pptx.enum.dml import MSO_COLOR_TYPE
                    ct = run.font.color.type
                    if ct is not None:
                        if ct.name == "RGB":
                            orig = run.font.color.rgb
                            run.font.color.rgb = closest_brand_text(
                                orig[0], orig[1], orig[2]
                            )
                        elif ct.name == "THEME":
                            run.font.color.rgb = (
                                C["blanc"] if is_title else C["bleu_profond"]
                            )
                except Exception:
                    pass

            # ── 3. Patch <a:rPr> and <a:endParaRPr> via XML ─────────────────
            _patch_rprs_in_elem(para._p, font_name, is_title)

    except Exception:
        pass


# ---------------------------------------------------------------------------
# Chart rebranding  (series colours + full typography)
# ---------------------------------------------------------------------------

def _rebrand_chart_txpr(txpr_el, font_name: str,
                         color: RGBColor | None = None):
    """
    Apply XERFI font/color to a <c:txPr> element used in axes,
    data-labels, and the chart legend.
    """
    try:
        p = txpr_el.find(qn("a:p"))
        if p is None:
            p = etree.SubElement(txpr_el, qn("a:p"))
        _set_para_default_font(p, font_name, color=color)

        # Also patch any existing <a:rPr> elements inside this txPr
        for rPr in txpr_el.iter(qn("a:rPr")):
            latin = rPr.find(qn("a:latin"))
            if latin is None:
                latin = etree.SubElement(rPr, qn("a:latin"))
            latin.set("typeface", font_name)
            if color is not None:
                sf = rPr.find(qn("a:solidFill"))
                if sf is None:
                    sf = etree.SubElement(rPr, qn("a:solidFill"))
                srgb = sf.find(qn("a:srgbClr"))
                if srgb is None:
                    srgb = etree.SubElement(sf, qn("a:srgbClr"))
                srgb.set("val", str(color).upper())
    except Exception:
        pass


def _rebrand_chart(chart):
    try:
        # ── Series colours ──────────────────────────────────────────────────
        for i, series in enumerate(chart.series):
            color = CHART_COLORS[i % len(CHART_COLORS)]
            hex6 = str(color)
            try:
                spPr = series._element.find(qn("c:spPr"))
                if spPr is None:
                    spPr = etree.SubElement(series._element, qn("c:spPr"))
                _set_solid_fill_xml(spPr, hex6)
            except Exception:
                pass

        # ── Chart typography ────────────────────────────────────────────────
        chart_elem = chart._element

        # Axes labels & titles → Inter, bleu_profond
        for txpr in chart_elem.iter(qn("c:txPr")):
            _rebrand_chart_txpr(txpr, FONT_BODY, color=C["bleu_profond"])

        # Chart title → Red Hat Display Bold, bleu_profond
        for title_el in chart_elem.iter(qn("c:title")):
            for p in title_el.iter(qn("a:p")):
                _set_para_default_font(
                    p, FONT_TITLE, bold=True, color=C["bleu_profond"]
                )
            for rPr in title_el.iter(qn("a:rPr")):
                try:
                    latin = rPr.find(qn("a:latin"))
                    if latin is None:
                        latin = etree.SubElement(rPr, qn("a:latin"))
                    latin.set("typeface", FONT_TITLE)
                    rPr.set("b", "1")
                except Exception:
                    pass

        # Data-label text inside series → Inter
        for dLbls in chart_elem.iter(qn("c:dLbls")):
            for txpr in dLbls.iter(qn("c:txPr")):
                _rebrand_chart_txpr(txpr, FONT_BODY, color=C["bleu_profond"])

        # Legend text → Inter
        for legend_el in chart_elem.iter(qn("c:legend")):
            for txpr in legend_el.iter(qn("c:txPr")):
                _rebrand_chart_txpr(txpr, FONT_BODY, color=C["bleu_profond"])

        # Plot area background → white
        for spPr in chart_elem.iter(qn("c:spPr")):
            parent_tag = spPr.getparent().tag if spPr.getparent() is not None else ""
            # Only whiten the plot area / chart area background, not series fills
            if parent_tag in (qn("c:plotArea"), qn("c:chartSpace")):
                try:
                    _set_solid_fill_xml(spPr, str(C["blanc"]))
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
                        fill.fore_color.rgb = closest_brand_fill(
                            orig[0], orig[1], orig[2]
                        )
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
# Margin enforcement — 12.91 mm safe area
# ---------------------------------------------------------------------------

def _enforce_margins(shape, slide_w: int, slide_h: int):
    """
    Move / resize a shape so it stays within the XERFI 12.91 mm safe area.
    Groups and large background shapes are skipped.
    The logo shape is exempt.
    """
    if getattr(shape, "name", "") == "XERFI_LOGO":
        return
    try:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            return
    except Exception:
        return

    # Exempt large background-filling shapes (covers >55% of slide in either dim)
    try:
        if shape.width > slide_w * 0.55 or shape.height > slide_h * 0.55:
            return
    except Exception:
        pass

    m = CONTENT_MARGIN
    try:
        # Horizontal
        if shape.left < m:
            overflow = m - shape.left
            shape.left = m
            new_w = shape.width - overflow
            if new_w > m:
                shape.width = new_w

        right = shape.left + shape.width
        if right > slide_w - m:
            new_w = slide_w - m - shape.left
            if new_w > m:
                shape.width = new_w

        # Vertical
        if shape.top < m:
            overflow = m - shape.top
            shape.top = m
            new_h = shape.height - overflow
            if new_h > m:
                shape.height = new_h

        bottom = shape.top + shape.height
        if bottom > slide_h - m:
            new_h = slide_h - m - shape.top
            if new_h > m:
                shape.height = new_h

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

    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        left, top, LOGO_W, LOGO_H
    )
    shape.name = "XERFI_LOGO"
    shape.fill.solid()
    shape.fill.fore_color.rgb = C["noir"]
    shape.line.fill.background()

    tf = shape.text_frame
    tf.word_wrap = False
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.07)
    tf.margin_bottom = Inches(0.0)

    tf.clear()
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    r = para.add_run()
    r.text = "XERFI"
    r.font.name = FONT_TITLE
    r.font.bold = True
    r.font.size = Pt(15)
    r.font.color.rgb = C["turquoise_clair"]


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def rebrand_presentation(prs: Presentation) -> Presentation:
    """Rebrand all slides in place and return the presentation."""
    slide_w = prs.slide_width
    slide_h = prs.slide_height

    for slide in prs.slides:
        _rebrand_background(slide)
        for shape in slide.shapes:
            _rebrand_shape(shape)
            _enforce_margins(shape, slide_w, slide_h)
        _add_logo(slide, slide_h)

    return prs
