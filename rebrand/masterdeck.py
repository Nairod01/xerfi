"""Generate a blank XERFI masterdeck with 9 slide templates."""
from __future__ import annotations

from pptx import Presentation
from pptx.chart.data import ChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor

from .brand import (
    C, FONT_TITLE, FONT_BODY,
    TITLE_SIZE, BODY_SIZE, SMALL_SIZE,
    SLIDE_W, SLIDE_H, LOGO_W, LOGO_H, LOGO_MARGIN,
    CHART_COLORS,
)

# ---------------------------------------------------------------------------
# Low-level helpers
# ---------------------------------------------------------------------------

def _blank_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H
    return prs


def _blank_slide(prs: Presentation):
    layout = prs.slide_layouts[6]  # Blank layout
    return prs.slides.add_slide(layout)


def _rect(slide, left, top, width, height, fill_color: RGBColor | None = None,
          line_color: RGBColor | None = None, line_width_pt: float = 0):
    shape = slide.shapes.add_shape(1, left, top, width, height)
    if fill_color is not None:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color is not None and line_width_pt > 0:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(line_width_pt)
    else:
        shape.line.fill.background()
    return shape


def _textbox(slide, left, top, width, height) :
    return slide.shapes.add_textbox(left, top, width, height)


def _run(para, text: str, font_name: str, size: Pt, bold: bool,
         color: RGBColor, italic: bool = False):
    run = para.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = size
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return run


def _add_logo(slide, slide_height: int):
    left = LOGO_MARGIN
    top  = slide_height - LOGO_H - LOGO_MARGIN
    shape = slide.shapes.add_shape(1, left, top, LOGO_W, LOGO_H)
    shape.name = "XERFI_LOGO"
    shape.fill.solid()
    shape.fill.fore_color.rgb = C["noir"]
    shape.line.fill.background()

    tf = shape.text_frame
    tf.word_wrap = False
    tf.margin_left  = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top   = Inches(0.04)

    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    _run(p1, "XE", FONT_TITLE, Pt(13), True, C["turquoise_clair"])

    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    _run(p2, "RFI", FONT_TITLE, Pt(13), True, C["turquoise_clair"])


def _logo_client_placeholder(slide, right_x, top_y):
    """Circle placeholder for client logo, top-right."""
    diam = Inches(0.9)
    left = right_x - diam - Inches(0.25)
    top  = top_y + Inches(0.15)
    circ = slide.shapes.add_shape(9, left, top, diam, diam)  # OVAL
    circ.fill.background()
    circ.line.color.rgb = C["bleu_profond"]
    circ.line.width = Pt(1.5)
    tf = circ.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _run(p, "Logo\nclient", FONT_BODY, Pt(9), False, C["bleu_profond"])


# ---------------------------------------------------------------------------
# Slide 1 — Titre
# ---------------------------------------------------------------------------

def _slide_titre(prs: Presentation):
    slide = _blank_slide(prs)
    W, H = SLIDE_W, SLIDE_H

    # Full-slide dark overlay (represents photo background)
    bg = _rect(slide, 0, 0, W, H, C["bleu_profond"])

    # Lighter overlay strip in centre-right to suggest photo area
    _rect(slide, W * 0.45, 0, W * 0.55, H, RGBColor(0x0d, 0x1a, 0x55))

    # XERFI logo block — centered top
    logo_w = Inches(1.8)
    logo_h = Inches(1.5)
    logo_left = (W - logo_w) / 2
    logo_top  = Inches(0.8)

    logo_bg = _rect(slide, logo_left, logo_top, logo_w, logo_h, C["noir"])
    tf = logo_bg.text_frame
    tf.margin_top = Inches(0.1)
    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    _run(p1, "XE", FONT_TITLE, Pt(30), True, C["turquoise_clair"])
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    _run(p2, "RFI", FONT_TITLE, Pt(30), True, C["turquoise_clair"])

    # Semi-transparent panel (title block)
    panel_left  = W * 0.30
    panel_top   = H * 0.42
    panel_w     = W * 0.42
    panel_h     = H * 0.42

    panel = _rect(slide, panel_left, panel_top, panel_w, panel_h,
                  RGBColor(0x19, 0x25, 0x6f))

    # Title placeholder text
    tb_title = _textbox(slide, panel_left + Inches(0.2), panel_top + Inches(0.15),
                        panel_w - Inches(0.4), Inches(0.9))
    p = tb_title.text_frame.paragraphs[0]
    _run(p, "TITRE DE LA PRÉSENTATION", FONT_TITLE, Pt(28), True, C["blanc"])

    # Date
    tb_date = _textbox(slide, panel_left + Inches(0.2), panel_top + Inches(1.1),
                       panel_w - Inches(0.4), Inches(0.4))
    p = tb_date.text_frame.paragraphs[0]
    _run(p, "MOIS XXXX", FONT_BODY, Pt(16), False, C["blanc"])

    # Presenter block with turquoise left border
    border_left = panel_left + Inches(0.2)
    border_top  = panel_top + Inches(1.7)
    _rect(slide, border_left, border_top, Inches(0.05), Inches(0.7),
          C["turquoise_clair"])

    tb_presenter = _textbox(slide, border_left + Inches(0.15), border_top,
                            panel_w - Inches(0.45), Inches(0.7))
    tf = tb_presenter.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    _run(p1, "Prénom Nom", FONT_BODY, Pt(14), True, C["blanc"])
    p2 = tf.add_paragraph()
    _run(p2, "Fonction", FONT_BODY, Pt(12), False, C["blanc"])

    slide.name = "01 — Titre"
    return slide


# ---------------------------------------------------------------------------
# Slide 2 — Section divider
# ---------------------------------------------------------------------------

def _slide_section(prs: Presentation):
    slide = _blank_slide(prs)
    W, H = SLIDE_W, SLIDE_H

    # Left half: white
    _rect(slide, 0, 0, W * 0.45, H, C["blanc"])

    # Right half: suggest photo (grey placeholder)
    _rect(slide, W * 0.45, 0, W * 0.55, H, RGBColor(0xcc, 0xcc, 0xcc))
    tb_ph = _textbox(slide, W * 0.55, H * 0.45, W * 0.3, Inches(0.4))
    p = tb_ph.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _run(p, "[ Photo ]", FONT_BODY, Pt(14), False, RGBColor(0x88, 0x88, 0x88))

    # Navy panel spanning center
    panel_left = W * 0.15
    panel_top  = H * 0.38
    panel_w    = W * 0.62
    panel_h    = H * 0.24
    _rect(slide, panel_left, panel_top, panel_w, panel_h, C["bleu_profond"])

    # Large turquoise number
    tb_num = _textbox(slide, panel_left + Inches(0.2), panel_top - Inches(0.05),
                      Inches(1.6), panel_h + Inches(0.1))
    p = tb_num.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _run(p, "01", FONT_TITLE, Pt(64), True, C["turquoise_clair"])

    # Section title
    tb_title = _textbox(slide, panel_left + Inches(2.0), panel_top + Inches(0.1),
                        panel_w - Inches(2.2), Inches(0.65))
    p = tb_title.text_frame.paragraphs[0]
    _run(p, "Titre de la section", FONT_TITLE, Pt(28), True, C["blanc"])

    # Subtitle
    tb_sub = _textbox(slide, panel_left + Inches(2.0), panel_top + Inches(0.75),
                      panel_w - Inches(2.2), Inches(0.35))
    p = tb_sub.text_frame.paragraphs[0]
    _run(p, "Sous-titre", FONT_BODY, Pt(15), True, C["blanc"])

    _add_logo(slide, H)
    slide.name = "02 — Section divider"
    return slide


# ---------------------------------------------------------------------------
# Slide 3 — Sommaire
# ---------------------------------------------------------------------------

def _slide_sommaire(prs: Presentation):
    slide = _blank_slide(prs)
    W, H = SLIDE_W, SLIDE_H

    # Dark background
    _rect(slide, 0, 0, W, H, C["bleu_profond"])

    # Title
    tb = _textbox(slide, Inches(0.6), Inches(0.5), Inches(8), Inches(0.9))
    p = tb.text_frame.paragraphs[0]
    _run(p, "SOMMAIRE", FONT_TITLE, Pt(46), True, C["turquoise_clair"])

    # Turquoise horizontal line under title
    _rect(slide, Inches(0.6), Inches(1.45), Inches(10), Inches(0.04),
          C["turquoise_clair"])

    # 5 numbered items
    items = [
        ("01", "Contexte & problématique"),
        ("02", "Notre approche"),
        ("03", "Livrables & méthodologie"),
        ("04", "Planning & organisation"),
        ("05", "Conditions & prochaines étapes"),
    ]
    start_y = Inches(1.7)
    item_h  = (H - start_y - Inches(0.5)) / len(items)

    for i, (num, label) in enumerate(items):
        y = start_y + i * item_h
        # Number in turquoise
        tb_num = _textbox(slide, Inches(0.6), y, Inches(0.8), item_h)
        p = tb_num.text_frame.paragraphs[0]
        _run(p, num, FONT_TITLE, Pt(22), True, C["turquoise_clair"])
        # Separator
        _rect(slide, Inches(1.5), y + Inches(0.12), Inches(0.03), Inches(0.3),
              C["turquoise_clair"])
        # Label
        tb_label = _textbox(slide, Inches(1.65), y, Inches(9), item_h)
        p = tb_label.text_frame.paragraphs[0]
        _run(p, label, FONT_BODY, Pt(20), False, C["blanc"])

    _add_logo(slide, H)
    slide.name = "03 — Sommaire"
    return slide


# ---------------------------------------------------------------------------
# Slide 4 — Texte simple
# ---------------------------------------------------------------------------

def _slide_texte(prs: Presentation):
    slide = _blank_slide(prs)
    W, H = SLIDE_W, SLIDE_H

    # White background
    _rect(slide, 0, 0, W, H, C["blanc"])

    # Title
    tb_title = _textbox(slide, Inches(0.5), Inches(0.35), W - Inches(1.0), Inches(0.9))
    p = tb_title.text_frame.paragraphs[0]
    _run(p, "Titre de la slide", FONT_TITLE, Pt(46), True, C["bleu_profond"])

    # Turquoise line under title
    _rect(slide, Inches(0.5), Inches(1.3), W - Inches(1.0), Inches(0.04),
          C["turquoise_clair"])

    # Subtitle
    tb_sub = _textbox(slide, Inches(0.5), Inches(1.45), W - Inches(1.0), Inches(0.4))
    p = tb_sub.text_frame.paragraphs[0]
    _run(p, "Sous-titre ou contexte", FONT_BODY, Pt(18), False, C["bleu_vif"])

    # Body text
    tb_body = _textbox(slide, Inches(0.5), Inches(2.0), W - Inches(1.0), H - Inches(2.8))
    tf = tb_body.text_frame
    tf.word_wrap = True
    bullets = [
        "Premier point clé de la présentation avec son contenu développé.",
        "Deuxième point important à aborder dans cette section.",
        "Troisième élément avec une information complémentaire.",
        "Quatrième point avec des données ou des faits marquants.",
    ]
    for i, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(8)
        _run(p, "• ", FONT_BODY, Pt(20), True, C["turquoise_clair"])
        _run(p, bullet, FONT_BODY, Pt(20), False, C["bleu_profond"])

    _add_logo(slide, H)
    slide.name = "04 — Texte simple"
    return slide


# ---------------------------------------------------------------------------
# Slide 5 — Split A (contenu gauche + panneau bleu droit)
# ---------------------------------------------------------------------------

def _slide_split_a(prs: Presentation):
    slide = _blank_slide(prs)
    W, H = SLIDE_W, SLIDE_H

    split = W * 0.62

    # Left: white
    _rect(slide, 0, 0, split, H, C["blanc"])

    # Right: blue panel
    _rect(slide, split, 0, W - split, H, C["bleu_vif"])

    # Title (left)
    tb_title = _textbox(slide, Inches(0.5), Inches(0.35), split - Inches(0.7), Inches(0.9))
    p = tb_title.text_frame.paragraphs[0]
    _run(p, "Titre de la slide", FONT_TITLE, Pt(40), True, C["bleu_profond"])

    # Subtitle (left)
    tb_sub = _textbox(slide, Inches(0.5), Inches(1.25), split - Inches(0.7), Inches(0.35))
    p = tb_sub.text_frame.paragraphs[0]
    _run(p, "1.3 – Sous-titre contextuel", FONT_BODY, Pt(16), False, C["bleu_profond"])

    # Body (left)
    tb_body = _textbox(slide, Inches(0.5), Inches(1.75), split - Inches(0.7), H - Inches(2.7))
    tf = tb_body.text_frame
    tf.word_wrap = True
    lines = [
        "Point principal avec son développement explicatif.",
        "Deuxième argument ou donnée clé de cette section.",
        "Troisième élément structurant la démonstration.",
    ]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(6)
        _run(p, line, FONT_BODY, Pt(18), False, C["bleu_profond"])

    # Right panel content
    rp_x = split + Inches(0.4)
    rp_w = W - split - Inches(0.5)

    tb_rp_title = _textbox(slide, rp_x, Inches(0.8), rp_w, Inches(0.8))
    p = tb_rp_title.text_frame.paragraphs[0]
    _run(p, "Éléments clés", FONT_TITLE, Pt(24), True, C["blanc"])

    # Turquoise line
    _rect(slide, rp_x, Inches(1.65), rp_w - Inches(0.2), Inches(0.04),
          C["turquoise_clair"])

    # Right panel items
    rp_items = [
        ("→", "Résultat ou indicateur clé 1"),
        ("→", "Résultat ou indicateur clé 2"),
        ("→", "Résultat ou indicateur clé 3"),
        ("→", "Résultat ou indicateur clé 4"),
    ]
    for i, (icon, text) in enumerate(rp_items):
        y = Inches(1.9) + i * Inches(1.1)
        tb = _textbox(slide, rp_x, y, rp_w, Inches(0.9))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        _run(p, icon + "  ", FONT_BODY, Pt(16), True, C["turquoise_clair"])
        _run(p, text, FONT_BODY, Pt(16), False, C["blanc"])

    _logo_client_placeholder(slide, W, 0)
    _add_logo(slide, H)
    slide.name = "05 — Split A"
    return slide


# ---------------------------------------------------------------------------
# Slide 6 — Split B (panneau bleu gauche + étapes droite)
# ---------------------------------------------------------------------------

def _slide_split_b(prs: Presentation):
    slide = _blank_slide(prs)
    W, H = SLIDE_W, SLIDE_H

    split = W * 0.42

    # Left: blue panel
    _rect(slide, 0, 0, split, H, C["bleu_vif"])

    # Right: white
    _rect(slide, split, 0, W - split, H, C["blanc"])

    # Left: title
    tb_title = _textbox(slide, Inches(0.4), Inches(0.35), split - Inches(0.5), Inches(0.9))
    tf = tb_title.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    _run(p, "Titre de section", FONT_TITLE, Pt(30), True, C["blanc"])

    # Turquoise underline
    _rect(slide, Inches(0.4), Inches(1.3), split - Inches(0.5), Inches(0.04),
          C["turquoise_clair"])

    # Left: body text
    tb_body = _textbox(slide, Inches(0.4), Inches(1.45), split - Inches(0.5), H - Inches(3.5))
    tf = tb_body.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    _run(p,
         "Description détaillée du contexte ou de la problématique abordée dans cette section de la présentation.",
         FONT_BODY, Pt(16), False, C["blanc"])

    # Left: photo placeholder
    ph_top = H - Inches(2.8)
    _rect(slide, Inches(0.4), ph_top, split - Inches(0.5), Inches(2.2),
          RGBColor(0x01, 0x3a, 0x8a))
    tb_ph = _textbox(slide, Inches(0.6), ph_top + Inches(0.8),
                     split - Inches(0.7), Inches(0.4))
    p = tb_ph.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _run(p, "[ Photo ]", FONT_BODY, Pt(13), False, RGBColor(0x99, 0xbb, 0xff))

    # Right: numbered steps
    steps = [
        ("01", "Titre étape 1",
         "Description concise de la première étape du processus ou de la méthodologie."),
        ("02", "Titre étape 2",
         "Description concise de la deuxième étape avec les éléments clés."),
    ]
    rp_x = split + Inches(0.5)
    rp_w = W - split - Inches(0.6)

    for i, (num, title, body) in enumerate(steps):
        y = Inches(1.2) + i * Inches(2.5)
        # Big yellow number
        tb_num = _textbox(slide, rp_x, y, Inches(1.5), Inches(1.4))
        p = tb_num.text_frame.paragraphs[0]
        _run(p, num, FONT_TITLE, Pt(72), True, C["jaune"])
        # Step title
        tb_st = _textbox(slide, rp_x + Inches(1.6), y + Inches(0.2),
                         rp_w - Inches(1.6), Inches(0.6))
        p = tb_st.text_frame.paragraphs[0]
        _run(p, title, FONT_BODY, Pt(20), True, C["vert_bleu_doux"])
        # Step body
        tb_sb = _textbox(slide, rp_x + Inches(1.6), y + Inches(0.8),
                         rp_w - Inches(1.6), Inches(0.9))
        tf = tb_sb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        _run(p, body, FONT_BODY, Pt(15), False, C["bleu_profond"])

    _logo_client_placeholder(slide, W, 0)
    _add_logo(slide, H)
    slide.name = "06 — Split B"
    return slide


# ---------------------------------------------------------------------------
# Slide 7 — Cards 2×2
# ---------------------------------------------------------------------------

def _slide_cards(prs: Presentation):
    slide = _blank_slide(prs)
    W, H = SLIDE_W, SLIDE_H

    _rect(slide, 0, 0, W, H, C["blanc"])

    # Title
    tb_title = _textbox(slide, Inches(0.5), Inches(0.25), W - Inches(1.0), Inches(0.9))
    p = tb_title.text_frame.paragraphs[0]
    _run(p, "Titre de la slide", FONT_TITLE, Pt(44), True, C["bleu_profond"])

    card_w = (W - Inches(1.4)) / 2
    card_h = (H - Inches(2.2)) / 2
    icon_h = Inches(0.65)
    title_h = Inches(0.55)
    body_h  = card_h - icon_h - title_h - Inches(0.1)

    cards = [
        ("Une démarche d'écoute", "Des études réalisées en co-construction avec chaque client et qui répondent à des besoins tout au long du projet"),
        ("Un centre d'enquêtes", "Des enquêteurs spécialisés dans le recueil d'informations et de données en milieu professionnel"),
        ("Le développement de méthodologies", "Des méthodes d'enquête, d'analyse et de traitement statistique éprouvées depuis 27 ans"),
        ("Des rapports clés en main", "Des supports et modes de restitutions adaptés (présentations, vidéos, tableaux de bord, etc.)"),
    ]

    for i, (title, body) in enumerate(cards):
        col = i % 2
        row = i // 2
        cx = Inches(0.5) + col * (card_w + Inches(0.4))
        cy = Inches(1.35) + row * (card_h + Inches(0.2))

        # Icon zone (light turquoise background)
        icon_bg = _rect(slide, cx, cy, icon_h, icon_h,
                        RGBColor(0xd0, 0xf5, 0xf8))
        # Black title banner
        _rect(slide, cx + icon_h, cy, card_w - icon_h, icon_h, C["noir"])

        # Title text in turquoise on black banner
        tb_ct = _textbox(slide, cx + icon_h + Inches(0.1), cy + Inches(0.06),
                         card_w - icon_h - Inches(0.15), icon_h - Inches(0.1))
        tf = tb_ct.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        _run(p, title, FONT_BODY, Pt(14), True, C["turquoise_clair"])

        # White body zone
        _rect(slide, cx, cy + icon_h, card_w, body_h + Inches(0.1),
              C["blanc"])
        # Border
        border = slide.shapes.add_shape(1, cx, cy, card_w, icon_h + body_h + Inches(0.1))
        border.fill.background()
        border.line.color.rgb = RGBColor(0xe0, 0xe0, 0xe0)
        border.line.width = Pt(0.75)

        # Body text
        tb_cb = _textbox(slide, cx + Inches(0.1), cy + icon_h + Inches(0.08),
                         card_w - Inches(0.2), body_h)
        tf = tb_cb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        _run(p, body, FONT_BODY, Pt(13), False, C["bleu_profond"])

    _add_logo(slide, H)
    slide.name = "07 — Cards 2×2"
    return slide


# ---------------------------------------------------------------------------
# Slide 8 — Data / Chart
# ---------------------------------------------------------------------------

def _slide_chart(prs: Presentation):
    slide = _blank_slide(prs)
    W, H = SLIDE_W, SLIDE_H

    _rect(slide, 0, 0, W, H, C["blanc"])

    # Title
    tb_title = _textbox(slide, Inches(0.5), Inches(0.25), W - Inches(1.0), Inches(0.8))
    p = tb_title.text_frame.paragraphs[0]
    _run(p, "Titre du graphique", FONT_TITLE, Pt(40), True, C["bleu_profond"])

    # Turquoise line
    _rect(slide, Inches(0.5), Inches(1.1), W - Inches(1.0), Inches(0.04),
          C["turquoise_clair"])

    # Source note (bottom)
    tb_src = _textbox(slide, Inches(0.5), H - Inches(0.55), W - Inches(1.5), Inches(0.4))
    p = tb_src.text_frame.paragraphs[0]
    _run(p, "Source : Xerfi | Données XXXX", FONT_BODY, Pt(11), False,
         RGBColor(0x88, 0x88, 0x88), italic=True)

    # Bar chart
    chart_data = ChartData()
    chart_data.categories = ["2020", "2021", "2022", "2023", "2024"]
    chart_data.add_series("Série A", (42, 56, 61, 58, 74))
    chart_data.add_series("Série B", (28, 34, 38, 44, 51))
    chart_data.add_series("Série C", (15, 18, 22, 19, 27))

    chart_left   = Inches(0.5)
    chart_top    = Inches(1.25)
    chart_width  = W - Inches(1.0)
    chart_height = H - Inches(2.2)

    chart_shape = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        chart_left, chart_top, chart_width, chart_height,
        chart_data
    )
    chart = chart_shape.chart

    # Apply XERFI colors to series
    from lxml import etree
    from pptx.oxml.ns import qn

    def _set_series_color(series, hex6: str):
        spPr = series._element.find(qn("c:spPr"))
        if spPr is None:
            spPr = etree.SubElement(series._element, qn("c:spPr"))
        # Remove existing fills
        for tag in ("a:solidFill", "a:gradFill", "a:pattFill", "a:noFill"):
            for el in spPr.findall(qn(tag)):
                spPr.remove(el)
        solid = etree.SubElement(spPr, qn("a:solidFill"))
        srgb  = etree.SubElement(solid, qn("a:srgbClr"))
        srgb.set("val", hex6.upper())

    series_colors = [str(CHART_COLORS[0]), str(CHART_COLORS[1]), str(CHART_COLORS[2])]
    for i, series in enumerate(chart.series):
        _set_series_color(series, series_colors[i % len(series_colors)])

    # Remove chart border and set white plot area
    try:
        chart.chart_style = 2
        plot = chart.plots[0]
        plot.gap_width = 100
    except Exception:
        pass

    _add_logo(slide, H)
    slide.name = "08 — Data Chart"
    return slide


# ---------------------------------------------------------------------------
# Slide 9 — Contact / Closing
# ---------------------------------------------------------------------------

def _slide_contact(prs: Presentation):
    slide = _blank_slide(prs)
    W, H = SLIDE_W, SLIDE_H

    split = W * 0.42

    # Left: white
    _rect(slide, 0, 0, split, H, C["blanc"])

    # Right: blue gradient (simulated with solid bleu vif)
    _rect(slide, split, 0, W - split, H, C["bleu_vif"])

    # Left: title
    tb_title = _textbox(slide, Inches(0.5), Inches(0.4), split - Inches(0.6), Inches(0.7))
    p = tb_title.text_frame.paragraphs[0]
    _run(p, "Votre contact", FONT_TITLE, Pt(36), True, C["bleu_profond"])

    # Left: photo placeholder with blue left border
    ph_left = Inches(0.5)
    ph_top  = Inches(1.3)
    ph_w    = split - Inches(1.2)
    ph_h    = Inches(2.6)
    # Blue border strip
    _rect(slide, ph_left, ph_top, Inches(0.08), ph_h, C["bleu_vif"])
    # Grey photo zone
    _rect(slide, ph_left + Inches(0.08), ph_top, ph_w - Inches(0.08), ph_h,
          RGBColor(0xcc, 0xcc, 0xcc))
    tb_ph = _textbox(slide, ph_left + Inches(0.5), ph_top + ph_h / 2 - Inches(0.2),
                     ph_w - Inches(0.7), Inches(0.4))
    p = tb_ph.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _run(p, "[ Photo ]", FONT_BODY, Pt(13), False, RGBColor(0x88, 0x88, 0x88))

    # Contact info
    info_top = ph_top + ph_h + Inches(0.3)
    tb_name = _textbox(slide, ph_left, info_top, split - Inches(0.6), Inches(0.55))
    p = tb_name.text_frame.paragraphs[0]
    _run(p, "Prénom Nom", FONT_BODY, Pt(20), True, C["turquoise_clair"])

    tb_role = _textbox(slide, ph_left, info_top + Inches(0.5), split - Inches(0.6), Inches(0.4))
    p = tb_role.text_frame.paragraphs[0]
    _run(p, "Titre & fonction", FONT_BODY, Pt(16), True, C["bleu_profond"])

    tb_email = _textbox(slide, ph_left, info_top + Inches(0.95), split - Inches(0.6), Inches(0.35))
    p = tb_email.text_frame.paragraphs[0]
    _run(p, "prenom.nom@xerfi.fr", FONT_BODY, Pt(15), False, C["bleu_profond"])

    # Right: XERFI logo large
    logo_w = Inches(3.0)
    logo_h = Inches(2.5)
    logo_left = split + (W - split - logo_w) / 2
    logo_top  = (H - logo_h) / 2 - Inches(0.5)

    logo_bg = _rect(slide, logo_left, logo_top, logo_w, logo_h, C["noir"])
    tf = logo_bg.text_frame
    tf.margin_top = Inches(0.15)
    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    _run(p1, "XE", FONT_TITLE, Pt(52), True, C["turquoise_clair"])
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    _run(p2, "RFI", FONT_TITLE, Pt(52), True, C["turquoise_clair"])

    # Tagline
    tb_tag = _textbox(slide, split + Inches(0.4), logo_top + logo_h + Inches(0.25),
                      W - split - Inches(0.5), Inches(0.6))
    tf = tb_tag.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _run(p, "Where insight drives action", FONT_BODY, Pt(18), False, C["blanc"])

    _add_logo(slide, H)
    slide.name = "09 — Contact"
    return slide


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def generate_masterdeck() -> Presentation:
    """Return a Presentation with 9 blank XERFI slide templates."""
    prs = _blank_prs()

    _slide_titre(prs)
    _slide_section(prs)
    _slide_sommaire(prs)
    _slide_texte(prs)
    _slide_split_a(prs)
    _slide_split_b(prs)
    _slide_cards(prs)
    _slide_chart(prs)
    _slide_contact(prs)

    return prs
