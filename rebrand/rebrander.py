"""Core XERFI rebranding engine — total remaniement."""
from __future__ import annotations

import colorsys
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt, Cm
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

from .brand import (
    C, FONT_TITLE, FONT_BODY,
    LOGO_W, LOGO_H, LOGO_MARGIN, SLIDE_W, SLIDE_H,
    CONTENT_MARGIN, CHART_COLORS,
    closest_brand_fill, closest_brand_text,
)

# ──────────────────────────────────────────────────────────────────────────────
# Constants
# ──────────────────────────────────────────────────────────────────────────────

# XERFI fill colors considered "dark" (→ white text)
_DARK_FILLS = {"19256f", "0157bd", "000000"}
_LIGHT_FILLS = {"ffffff"}


# ──────────────────────────────────────────────────────────────────────────────
# Low-level XML helpers
# ──────────────────────────────────────────────────────────────────────────────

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
    """Replace any fill on a spPr / similar element with a solid XERFI color."""
    for tag in ("a:solidFill", "a:gradFill", "a:pattFill", "a:blipFill",
                "a:noFill", "a:grpFill"):
        for el in parent_el.findall(qn(tag)):
            parent_el.remove(el)
    solid = etree.SubElement(parent_el, qn("a:solidFill"))
    srgb  = etree.SubElement(solid, qn("a:srgbClr"))
    srgb.set("val", hex6.upper())


def _resolve_theme_fill(shape) -> RGBColor | None:
    """Map a theme fill to the nearest XERFI color."""
    try:
        fc = shape.fill.fore_color
        if fc.type is None:
            return None
        from pptx.enum.dml import MSO_COLOR_TYPE
        if fc.type.name == "THEME":
            _map = {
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
            return _map.get(fc.theme_color, C["bleu_profond"])
    except Exception:
        pass
    return None


# ──────────────────────────────────────────────────────────────────────────────
# XML-level font / color helpers (applied to individual rPr elements)
# ──────────────────────────────────────────────────────────────────────────────

def _apply_font_to_rpr(rpr, font_name: str, bold: bool | None = None,
                        color: RGBColor | None = None, size_pt: float | None = None):
    """
    Write font settings directly into an <a:rPr> or <a:defRPr> element.
    Handles latin, bold, color and font-size.
    """
    try:
        # Font face
        latin = rpr.find(qn("a:latin"))
        if latin is None:
            latin = etree.SubElement(rpr, qn("a:latin"))
        latin.set("typeface", font_name)
        # Mirror to cs / ea so that complex-script text also uses our font
        for override_tag in ("a:cs", "a:ea"):
            el = rpr.find(qn(override_tag))
            if el is not None:
                el.set("typeface", font_name)

        if bold is not None:
            rpr.set("b", "1" if bold else "0")

        if size_pt is not None:
            rpr.set("sz", str(int(size_pt * 100)))

        if color is not None:
            # Remove any existing fill/schemeClr/sysClr
            for sf in rpr.findall(qn("a:solidFill")):
                rpr.remove(sf)
            for sc in rpr.findall(qn("a:schemeClr")):
                rpr.remove(sc)
            sf = etree.SubElement(rpr, qn("a:solidFill"))
            srgb = etree.SubElement(sf, qn("a:srgbClr"))
            srgb.set("val", str(color).upper())
    except Exception:
        pass


def _ensure_para_defrpr(p_elem, font_name: str, bold: bool = False,
                         color: RGBColor | None = None):
    """Ensure <a:pPr><a:defRPr> exists and carries our font."""
    try:
        pPr = p_elem.find(qn("a:pPr"))
        if pPr is None:
            pPr = etree.Element(qn("a:pPr"))
            p_elem.insert(0, pPr)
        defRPr = pPr.find(qn("a:defRPr"))
        if defRPr is None:
            defRPr = etree.SubElement(pPr, qn("a:defRPr"))
        _apply_font_to_rpr(defRPr, font_name, bold=bold, color=color)
    except Exception:
        pass


def _ensure_run_rpr(r_elem, font_name: str, bold: bool | None = None,
                     color: RGBColor | None = None):
    """Ensure <a:rPr> exists on a run and carries our font."""
    try:
        rPr = r_elem.find(qn("a:rPr"))
        if rPr is None:
            rPr = etree.Element(qn("a:rPr"))
            rPr.set("lang", "fr-FR")
            r_elem.insert(0, rPr)
        _apply_font_to_rpr(rPr, font_name, bold=bold, color=color)
    except Exception:
        pass


def _patch_paragraph(p_elem, font_name: str, is_title: bool,
                      text_color: RGBColor):
    """Apply font + color to every run and default-run-properties in a paragraph."""
    bold = True if is_title else None
    _ensure_para_defrpr(p_elem, font_name, bold=bool(bold), color=text_color)
    for r in p_elem.findall(qn("a:r")):
        _ensure_run_rpr(r, font_name, bold=bold, color=text_color)
    for ep in p_elem.findall(qn("a:endParaRPr")):
        _apply_font_to_rpr(ep, font_name, bold=bold, color=text_color)


# ──────────────────────────────────────────────────────────────────────────────
# Fill rebranding
# ──────────────────────────────────────────────────────────────────────────────

def _shape_spPr(shape):
    """Return the spPr element of a shape, or None."""
    el = shape._element
    spPr = el.find(qn("p:spPr"))
    if spPr is None:
        spPr = el.find(qn("p:grpSpPr"))
    return spPr


def _rebrand_fill(shape) -> str | None:
    """
    Remap shape fill to the XERFI palette.
    Returns the resulting hex color string (no '#'), or None.
    """
    try:
        fill  = shape.fill
        ftype = fill.type
        if ftype is None:
            return None

        if ftype.name == "SOLID":
            try:
                orig  = fill.fore_color.rgb
                new_c = closest_brand_fill(orig[0], orig[1], orig[2])
            except Exception:
                new_c = _resolve_theme_fill(shape) or C["bleu_profond"]
            spPr = _shape_spPr(shape)
            if spPr is not None:
                _set_solid_fill_xml(spPr, str(new_c))
            else:
                try:
                    fill.fore_color.rgb = new_c
                except Exception:
                    pass
            return str(new_c).lower()

        elif ftype.name == "GRADIENT":
            # Convert gradient → solid using nearest brand color from first stop
            try:
                stops = fill.gradient_stops
                orig  = stops[0].color.rgb if stops else None
                solid_c = (closest_brand_fill(orig[0], orig[1], orig[2])
                           if orig else C["bleu_vif"])
            except Exception:
                solid_c = C["bleu_vif"]
            spPr = _shape_spPr(shape)
            if spPr is not None:
                _set_solid_fill_xml(spPr, str(solid_c))
            else:
                try:
                    fill.solid()
                    fill.fore_color.rgb = solid_c
                except Exception:
                    pass
            return str(solid_c).lower()

        elif ftype.name == "BACKGROUND":
            return None  # transparent

    except Exception:
        pass
    return None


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


# ──────────────────────────────────────────────────────────────────────────────
# Text rebranding  (context-aware: adapts to fill color)
# ──────────────────────────────────────────────────────────────────────────────

def _text_color_for_bg(fill_hex: str | None) -> RGBColor:
    """
    Choose readable XERFI text color given the background fill hex.
    Dark bg  → blanc
    Light bg → bleu_profond
    """
    if fill_hex and fill_hex.lstrip("#").lower() in _DARK_FILLS:
        return C["blanc"]
    return C["bleu_profond"]


def _rebrand_text_frame(tf, is_title: bool = False,
                         fill_hex: str | None = None):
    """
    Apply XERFI typography to every paragraph/run in a text frame.
    fill_hex: hex of the shape's background (determines text color).
    """
    font_name  = FONT_TITLE if is_title else FONT_BODY
    text_color = _text_color_for_bg(fill_hex)

    try:
        txBody = tf._txBody

        # 1. Patch lstStyle defPPr
        for lstStyle in txBody.findall(qn("a:lstStyle")):
            defPPr = lstStyle.find(qn("a:defPPr"))
            if defPPr is None:
                defPPr = etree.SubElement(lstStyle, qn("a:defPPr"))
            _ensure_para_defrpr(defPPr, font_name,
                                 bold=is_title, color=text_color)

        # 2. Patch every paragraph
        for para in tf.paragraphs:
            _patch_paragraph(para._p, font_name, is_title, text_color)

        # 3. python-pptx API pass (belt-and-suspenders)
        for para in tf.paragraphs:
            for run in para.runs:
                try:
                    run.font.name  = font_name
                    if is_title:
                        run.font.bold = True
                    run.font.color.rgb = text_color
                except Exception:
                    pass

    except Exception:
        pass


# ──────────────────────────────────────────────────────────────────────────────
# Chart rebranding  (bar, line, area, pie, doughnut …)
# ──────────────────────────────────────────────────────────────────────────────

_PIE_TAGS = {"c:pieChart", "c:pie3DChart", "c:doughnutChart", "c:ofPieChart"}


def _is_pie_like(chart_elem) -> bool:
    for tag in _PIE_TAGS:
        if chart_elem.find(".//" + qn(tag)) is not None:
            return True
    return False


def _count_pie_points(series_elem) -> int:
    """Return the number of data points in a pie series."""
    for cache_tag in ("c:numCache", "c:strCache"):
        for cache in series_elem.iter(qn(cache_tag)):
            pt_cnt = cache.find(qn("c:ptCount"))
            if pt_cnt is not None:
                return int(pt_cnt.get("val", "0"))
            pts = cache.findall(qn("c:pt"))
            if pts:
                return len(pts)
    # Fallback: count existing dPt elements or use default
    dpts = series_elem.findall(qn("c:dPt"))
    return max(len(dpts), len(CHART_COLORS))


def _rebrand_chart_text_elem(chart_elem):
    """Apply XERFI typography to all c:txPr and chart titles."""
    # All axes / data-label / legend text → Inter, bleu_profond
    for txpr in chart_elem.iter(qn("c:txPr")):
        try:
            p = txpr.find(qn("a:p"))
            if p is None:
                p = etree.SubElement(txpr, qn("a:p"))
            _ensure_para_defrpr(p, FONT_BODY, bold=False,
                                 color=C["bleu_profond"])
            for r in txpr.iter(qn("a:r")):
                _ensure_run_rpr(r, FONT_BODY, bold=False,
                                 color=C["bleu_profond"])
        except Exception:
            pass

    # Chart title → Red Hat Display Bold, bleu_profond
    for title_el in chart_elem.findall(".//" + qn("c:title")):
        for p in title_el.iter(qn("a:p")):
            _ensure_para_defrpr(p, FONT_TITLE, bold=True,
                                 color=C["bleu_profond"])
            for r in p.findall(qn("a:r")):
                _ensure_run_rpr(r, FONT_TITLE, bold=True,
                                 color=C["bleu_profond"])


def _rebrand_chart(chart):
    try:
        chart_elem = chart._element
        pie = _is_pie_like(chart_elem)

        for i, series in enumerate(chart.series):
            series_color = CHART_COLORS[i % len(CHART_COLORS)]

            # ── Series-level fill (works for bar / line / area) ───────────────
            try:
                spPr = series._element.find(qn("c:spPr"))
                if spPr is None:
                    spPr = etree.SubElement(series._element, qn("c:spPr"))
                _set_solid_fill_xml(spPr, str(series_color))
                # Remove series-level border (cleaner look)
                for ln in spPr.findall(qn("a:ln")):
                    spPr.remove(ln)
            except Exception:
                pass

            # ── Pie / doughnut: color each slice via c:dPt ───────────────────
            if pie:
                try:
                    n_pts = _count_pie_points(series._element)
                    for j in range(n_pts):
                        pt_color = CHART_COLORS[j % len(CHART_COLORS)]

                        # Find or create dPt for index j
                        dPt = None
                        for existing in series._element.findall(qn("c:dPt")):
                            idx_el = existing.find(qn("c:idx"))
                            if idx_el is not None and idx_el.get("val") == str(j):
                                dPt = existing
                                break

                        if dPt is None:
                            dPt = etree.Element(qn("c:dPt"))
                            idx_el = etree.SubElement(dPt, qn("c:idx"))
                            idx_el.set("val", str(j))
                            # Insert before series spPr
                            spPr_el = series._element.find(qn("c:spPr"))
                            if spPr_el is not None:
                                spPr_el.addprevious(dPt)
                            else:
                                series._element.append(dPt)

                        pt_spPr = dPt.find(qn("c:spPr"))
                        if pt_spPr is None:
                            pt_spPr = etree.SubElement(dPt, qn("c:spPr"))
                        _set_solid_fill_xml(pt_spPr, str(pt_color))
                except Exception:
                    pass

        # ── Typography ────────────────────────────────────────────────────────
        _rebrand_chart_text_elem(chart_elem)

        # ── Plot area + chart space → white background ────────────────────────
        for container_tag in (qn("c:plotArea"), qn("c:chartSpace")):
            for container in chart_elem.iter(container_tag):
                spPr = container.find(qn("c:spPr"))
                if spPr is None:
                    spPr = etree.SubElement(container, qn("c:spPr"))
                _set_solid_fill_xml(spPr, str(C["blanc"]))

    except Exception:
        pass


# ──────────────────────────────────────────────────────────────────────────────
# Table rebranding
# ──────────────────────────────────────────────────────────────────────────────

def _rebrand_table(table):
    try:
        for row_idx, row in enumerate(table.rows):
            for cell in row.cells:
                fill_hex = None
                try:
                    cfill = cell.fill
                    if cfill.type is not None and cfill.type.name == "SOLID":
                        orig    = cfill.fore_color.rgb
                        new_c   = closest_brand_fill(orig[0], orig[1], orig[2])
                        cfill.fore_color.rgb = new_c
                        fill_hex = str(new_c).lower()
                except Exception:
                    pass
                _rebrand_text_frame(cell.text_frame,
                                    is_title=(row_idx == 0),
                                    fill_hex=fill_hex)
    except Exception:
        pass


# ──────────────────────────────────────────────────────────────────────────────
# Shape dispatch
# ──────────────────────────────────────────────────────────────────────────────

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

    fill_hex = _rebrand_fill(shape)
    _rebrand_line(shape)

    if shape.has_text_frame:
        _rebrand_text_frame(
            shape.text_frame,
            is_title=_is_title_placeholder(shape),
            fill_hex=fill_hex,
        )

    if shape.has_chart:
        _rebrand_chart(shape.chart)

    if shape.has_table:
        _rebrand_table(shape.table)


# ──────────────────────────────────────────────────────────────────────────────
# Slide background
# ──────────────────────────────────────────────────────────────────────────────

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


# ──────────────────────────────────────────────────────────────────────────────
# Layout restructuring — fit all content within the 12.91 mm safe area
# ──────────────────────────────────────────────────────────────────────────────

def _is_background_shape(shape, slide_w: int, slide_h: int) -> bool:
    """
    Returns True for large structural/background shapes that should not be moved.
    Rules:
    - Shapes with text, charts or tables are ALWAYS content (never background).
    - Shapes covering ≥65% of slide width OR height are background.
    """
    try:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            return False
        if shape.has_chart or shape.has_table:
            return False
        if shape.has_text_frame and shape.text_frame.text.strip():
            return False
        return shape.width >= slide_w * 0.65 or shape.height >= slide_h * 0.65
    except Exception:
        return False


def _scale_text_sizes(tf, scale: float):
    """Proportionally resize all explicit font sizes in a text frame."""
    if abs(scale - 1.0) < 0.02:
        return
    try:
        for para in tf.paragraphs:
            for run in para.runs:
                try:
                    if run.font.size is not None:
                        new_pt = max(8.0, run.font.size.pt * scale)
                        run.font.size = Pt(new_pt)
                except Exception:
                    pass
    except Exception:
        pass


def _restructure_slide(slide, slide_w: int, slide_h: int):
    """
    Scale and center all floating content so that:
    1. Everything lies within the 12.91 mm safe area.
    2. Content that is smaller than 75% of the safe area is expanded to fill it.
    Backgrounds shapes and the XERFI logo are left untouched.
    """
    m             = int(CONTENT_MARGIN)
    logo_reserve  = int(LOGO_H + LOGO_MARGIN * 2)
    safe_left     = m
    safe_top      = m
    safe_right    = slide_w - m
    safe_bottom   = slide_h - m           # bottom safe boundary
    safe_w        = safe_right - safe_left
    # Reserve a strip at the bottom for the logo
    content_bottom = slide_h - m - logo_reserve
    safe_h         = content_bottom - safe_top

    # Collect moveable shapes
    moveable: list = []
    for shape in slide.shapes:
        if getattr(shape, "name", "") == "XERFI_LOGO":
            continue
        if _is_background_shape(shape, slide_w, slide_h):
            continue
        try:
            # Verify attributes are accessible
            _ = shape.left, shape.top, shape.width, shape.height
            moveable.append(shape)
        except Exception:
            continue

    if not moveable:
        return

    # Compute bounding box of all moveable content
    try:
        min_l = min(s.left for s in moveable)
        min_t = min(s.top  for s in moveable)
        max_r = max(s.left + s.width  for s in moveable)
        max_b = max(s.top  + s.height for s in moveable)
    except Exception:
        return

    content_w = max_r - min_l
    content_h = max_b - min_t
    if content_w <= 0 or content_h <= 0:
        return

    # Scale factor:
    #  - Shrink if content overflows the safe area.
    #  - Expand (up to 1.25×) if content is smaller than 75% of safe area.
    scale_down = min(safe_w / content_w, safe_h / content_h)
    scale_up   = min(1.25, safe_w / content_w, safe_h / content_h)
    if scale_down < 1.0:
        scale = scale_down           # must shrink
    elif scale_up > 1.05:
        scale = scale_up             # can usefully expand
    else:
        scale = 1.0                  # already fits well

    new_w = content_w * scale
    new_h = content_h * scale

    # Center horizontally and vertically in the safe area
    offset_x = safe_left + (safe_w - new_w) / 2 - min_l * scale
    offset_y = safe_top  + (safe_h - new_h) / 2 - min_t * scale

    for shape in moveable:
        try:
            new_l = int(shape.left  * scale + offset_x)
            new_t = int(shape.top   * scale + offset_y)
            new_sw = max(int(shape.width  * scale), m * 2)
            new_sh = max(int(shape.height * scale), m)

            shape.left   = new_l
            shape.top    = new_t
            shape.width  = new_sw
            shape.height = new_sh

            if scale != 1.0 and shape.has_text_frame:
                _scale_text_sizes(shape.text_frame, scale)
        except Exception:
            pass


# ──────────────────────────────────────────────────────────────────────────────
# Logo placement
# ──────────────────────────────────────────────────────────────────────────────

def _remove_existing_logo(slide):
    to_remove = [s for s in slide.shapes
                 if getattr(s, "name", "") == "XERFI_LOGO"]
    for shape in to_remove:
        sp = shape._element
        sp.getparent().remove(sp)


def _add_logo(slide, slide_height: int):
    _remove_existing_logo(slide)
    left = LOGO_MARGIN
    top  = slide_height - LOGO_H - LOGO_MARGIN

    shape = slide.shapes.add_shape(1, left, top, LOGO_W, LOGO_H)
    shape.name = "XERFI_LOGO"
    shape.fill.solid()
    shape.fill.fore_color.rgb = C["noir"]
    shape.line.fill.background()

    tf = shape.text_frame
    tf.word_wrap  = False
    tf.margin_left   = Inches(0.08)
    tf.margin_right  = Inches(0.08)
    tf.margin_top    = Inches(0.07)
    tf.margin_bottom = Inches(0.0)
    tf.clear()

    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    r = para.add_run()
    r.text             = "XERFI"
    r.font.name        = FONT_TITLE
    r.font.bold        = True
    r.font.size        = Pt(15)
    r.font.color.rgb   = C["turquoise_clair"]


# ──────────────────────────────────────────────────────────────────────────────
# Public API
# ──────────────────────────────────────────────────────────────────────────────

def rebrand_presentation(prs: Presentation) -> Presentation:
    """Rebrand all slides in place and return the presentation."""
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)

    for slide in prs.slides:
        _rebrand_background(slide)
        for shape in slide.shapes:
            _rebrand_shape(shape)
        _restructure_slide(slide, slide_w, slide_h)
        _add_logo(slide, slide_h)

    return prs
