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

# Light placeholder background — very light navy tint, XERFI-compatible
_PHOTO_BG_LIGHT = RGBColor(0xd8, 0xdc, 0xf2)   # light lavender-blue
_PHOTO_BG_DARK  = RGBColor(0x0e, 0x1a, 0x52)    # deep navy variant
_PHOTO_TEXT     = RGBColor(0x7a, 0x88, 0xcc)     # soft blue for "[Photo]"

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


def _textbox(slide, left, top, width, height):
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
    tf.margin_left  = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top   = Inches(0.07)
    tf.margin_bottom = Inches(0.0)

    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _run(p, "XERFI", FONT_TITLE, Pt(15), True, C["turquoise_clair"])


def _photo_placeholder(slide, left, top, width, height, dark: bool = False):
    """Branded photo placeholder rectangle with centered "[Photo]" label."""
    bg_color = _PHOTO_BG_DARK if dark else _PHOTO_BG_LIGHT
    _rect(slide, left, top, width, height, bg_color)
    # Centered label
    lbl = _textbox(slide, left + Inches(0.1), top + (height - Inches(0.4)) / 2,
                   width - Inches(0.2), Inches(0.4))
    p = lbl.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _run(p, "[ Photo ]", FONT_BODY, Pt(13), False, _PHOTO_TEXT, italic=True)


def _logo_client_placeholder(slide, right_x, top_y):
    """Circle placeholder for client logo, top-right."""
    diam = Inches(0.9)
    left = right_x - diam - Inches(0.25)
    top  = top_y + Inches(0.2)
    circ = slide.shapes.add_shape(9, left, top, diam, diam)  # OVAL
    circ.fill.solid()
    circ.fill.fore_color.rgb = _PHOTO_BG_LIGHT
    circ.line.color.rgb = C["bleu_vif"]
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

    # Full-bleed background: bleu profond on left, deep dark on right (photo zone)
    _rect(slide, 0, 0, W * 0.5, H, C["bleu_profond"])
    _rect(slide, W * 0.5, 0, W * 0.5, H, _PHOTO_BG_DARK)

    # Subtle turquoise accent bar along the very top
    _rect(slide, 0, 0, W, Inches(0.07), C["turquoise_clair"])

    # XERFI large logo block — top-center
    logo_w = Inches(2.4)
    logo_h = Inches(0.72)
    logo_left = (W - logo_w) / 2
    logo_top  = Inches(0.6)

    logo_bg = _rect(slide, logo_left, logo_top, logo_w, logo_h, C["noir"])
    tf = logo_bg.text_frame
    tf.margin_top   = Inches(0.14)
    tf.margin_left  = Inches(0.1)
    tf.margin_right = Inches(0.1)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _run(p, "XERFI", FONT_TITLE, Pt(34), True, C["turquoise_clair"])

    # Title panel — centered, slightly below mid
    panel_left = W * 0.12
    panel_top  = H * 0.40
    panel_w    = W * 0.76
    panel_h    = H * 0.45

    _rect(slide, panel_left, panel_top, panel_w, panel_h,
          RGBColor(0x19, 0x25, 0x6f))

    # Turquoise left accent stripe on panel
    _rect(slide, panel_left, panel_top, Inches(0.08), panel_h, C["turquoise_clair"])

    # Title text
    tb_title = _textbox(slide,
                        panel_left + Inches(0.28), panel_top + Inches(0.18),
                        panel_w - Inches(0.4), Inches(1.1))
    tf = tb_title.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    _run(p, "TITRE DE LA PRÉSENTATION", FONT_TITLE, Pt(32), True, C["blanc"])

    # Date
    tb_date = _textbox(slide,
                       panel_left + Inches(0.28), panel_top + Inches(1.35),
                       panel_w - Inches(0.4), Inches(0.38))
    p = tb_date.text_frame.paragraphs[0]
    _run(p, "MOIS XXXX", FONT_BODY, Pt(16), False, C["turquoise_clair"])

    # Separator
    _rect(slide, panel_left + Inches(0.28), panel_top + Inches(1.82),
          panel_w - Inches(0.56), Inches(0.025), C["turquoise_clair"])

    # Presenter block
    tb_presenter = _textbox(slide,
                            panel_left + Inches(0.28), panel_top + Inches(1.96),
                            panel_w - Inches(0.56), Inches(0.7))
    tf = tb_presenter.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    _run(p1, "Prénom Nom", FONT_BODY, Pt(15), True, C["blanc"])
    p2 = tf.add_paragraph()
    _run(p2, "Fonction — Xerfi", FONT_BODY, Pt(13), False, C["turquoise_clair"])

    slide.name = "01 — Titre"
    return slide


# ---------------------------------------------------------------------------
# Slide 2 — Section divider
# ---------------------------------------------------------------------------

def _slide_section(prs: Presentation):
    slide = _blank_slide(prs)
    W, H = SLIDE_W, SLIDE_H

    # Left half: white
    _rect(slide, 0, 0, W * 0.48, H, C["blanc"])

    # Right half: photo placeholder
    _photo_placeholder(slide, W * 0.48, 0, W * 0.52, H, dark=False)

    # Top accent bar
    _rect(slide, 0, 0, W * 0.48, Inches(0.07), C["turquoise_clair"])

    # Navy panel spanning the split line
    panel_left = W * 0.12
    panel_top  = H * 0.36
    panel_w    = W * 0.68
    panel_h    = H * 0.28
    _rect(slide, panel_left, panel_top, panel_w, panel_h, C["bleu_profond"])

    # Large turquoise section number
    tb_num = _textbox(slide, panel_left + Inches(0.22), panel_top - Inches(0.1),
                      Inches(1.8), panel_h + Inches(0.15))
    p = tb_num.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _run(p, "01", FONT_TITLE, Pt(72), True, C["turquoise_clair"])

    # Section title
    tb_title = _textbox(slide, panel_left + Inches(2.2), panel_top + Inches(0.1),
                        panel_w - Inches(2.45), Inches(0.75))
    p = tb_title.text_frame.paragraphs[0]
    _run(p, "Titre de la section", FONT_TITLE, Pt(30), True, C["blanc"])

    # Subtitle
    tb_sub = _textbox(slide, panel_left + Inches(2.2), panel_top + Inches(0.88),
                      panel_w - Inches(2.45), Inches(0.38))
    p = tb_sub.text_frame.paragraphs[0]
    _run(p, "Sous-titre ou accroche", FONT_BODY, Pt(16), False, C["turquoise_clair"])

    _add_logo(slide, H)
    slide.name = "02 — Section divider"
    return slide


# ---------------------------------------------------------------------------
# Slide 3 — Sommaire
# ---------------------------------------------------------------------------

def _slide_sommaire(prs: Presentation):
    slide = _blank_slide(prs)
    W, H = SLIDE_W, SLIDE_H

    # Background: bleu profond
    _rect(slide, 0, 0, W, H, C["bleu_profond"])

    # Right accent band in turquoise
    _rect(slide, W - Inches(0.18), 0, Inches(0.18), H, C["turquoise_clair"])

    # Title
    tb = _textbox(slide, Inches(0.65), Inches(0.48), Inches(9), Inches(0.88))
    p = tb.text_frame.paragraphs[0]
    _run(p, "SOMMAIRE", FONT_TITLE, Pt(48), True, C["turquoise_clair"])

    # Turquoise line under title
    _rect(slide, Inches(0.65), Inches(1.42), W - Inches(1.0), Inches(0.05),
          C["turquoise_clair"])

    # 5 numbered items
    items = [
        ("01", "Contexte & problématique"),
        ("02", "Notre approche"),
        ("03", "Livrables & méthodologie"),
        ("04", "Planning & organisation"),
        ("05", "Conditions & prochaines étapes"),
    ]
    start_y = Inches(1.65)
    item_h  = (H - start_y - Inches(0.55)) / len(items)

    for i, (num, label) in enumerate(items):
        y = start_y + i * item_h
        # Number chip: turquoise bg
        chip = _rect(slide, Inches(0.65), y + Inches(0.08),
                     Inches(0.72), Inches(0.44), C["turquoise_clair"])
        tb_num = _textbox(slide, Inches(0.65), y + Inches(0.06),
                          Inches(0.72), Inches(0.48))
        p = tb_num.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        _run(p, num, FONT_TITLE, Pt(20), True, C["bleu_profond"])
        # Label
        tb_label = _textbox(slide, Inches(1.55), y, Inches(10.0), item_h)
        p = tb_label.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        _run(p, label, FONT_BODY, Pt(21), False, C["blanc"])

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

    # Left accent bar
    _rect(slide, 0, 0, Inches(0.12), H, C["bleu_profond"])

    # Title
    tb_title = _textbox(slide, Inches(0.5), Inches(0.32),
                        W - Inches(0.9), Inches(0.92))
    tf = tb_title.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    _run(p, "Titre de la slide", FONT_TITLE, Pt(46), True, C["bleu_profond"])

    # Turquoise line under title
    _rect(slide, Inches(0.5), Inches(1.28), W - Inches(1.0), Inches(0.05),
          C["turquoise_clair"])

    # Subtitle
    tb_sub = _textbox(slide, Inches(0.5), Inches(1.42),
                      W - Inches(1.0), Inches(0.42))
    p = tb_sub.text_frame.paragraphs[0]
    _run(p, "Sous-titre ou contexte", FONT_BODY, Pt(18), False, C["bleu_vif"])

    # Body text
    tb_body = _textbox(slide, Inches(0.5), Inches(1.98),
                       W - Inches(1.0), H - Inches(2.78))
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
        p.space_before = Pt(10)
        _run(p, "▸  ", FONT_BODY, Pt(18), True, C["turquoise_clair"])
        _run(p, bullet, FONT_BODY, Pt(18), False, C["bleu_profond"])

    _add_logo(slide, H)
    slide.name = "04 — Texte simple"
    return slide


# ---------------------------------------------------------------------------
# Slide 5 — Split A (contenu gauche + panneau bleu droit)
# ---------------------------------------------------------------------------

def _slide_split_a(prs: Presentation):
    slide = _blank_slide(prs)
    W, H = SLIDE_W, SLIDE_H

    split = W * 0.60

    # Left: white
    _rect(slide, 0, 0, split, H, C["blanc"])

    # Right: blue panel
    _rect(slide, split, 0, W - split, H, C["bleu_profond"])

    # Top accent bar (left side only)
    _rect(slide, 0, 0, split, Inches(0.07), C["turquoise_clair"])

    # Title (left)
    tb_title = _textbox(slide, Inches(0.5), Inches(0.32),
                        split - Inches(0.65), Inches(0.95))
    tf = tb_title.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    _run(p, "Titre de la slide", FONT_TITLE, Pt(40), True, C["bleu_profond"])

    # Turquoise underline
    _rect(slide, Inches(0.5), Inches(1.3), split - Inches(0.65), Inches(0.05),
          C["turquoise_clair"])

    # Subtitle (left)
    tb_sub = _textbox(slide, Inches(0.5), Inches(1.44),
                      split - Inches(0.65), Inches(0.38))
    p = tb_sub.text_frame.paragraphs[0]
    _run(p, "1.3 – Sous-titre contextuel", FONT_BODY, Pt(16), False, C["bleu_vif"])

    # Body (left)
    tb_body = _textbox(slide, Inches(0.5), Inches(1.95),
                       split - Inches(0.65), H - Inches(2.8))
    tf = tb_body.text_frame
    tf.word_wrap = True
    lines = [
        "Point principal avec son développement explicatif.",
        "Deuxième argument ou donnée clé de cette section.",
        "Troisième élément structurant la démonstration.",
    ]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(8)
        _run(p, "▸  ", FONT_BODY, Pt(17), True, C["turquoise_clair"])
        _run(p, line, FONT_BODY, Pt(17), False, C["bleu_profond"])

    # Right panel content
    rp_x = split + Inches(0.38)
    rp_w = W - split - Inches(0.48)

    tb_rp_title = _textbox(slide, rp_x, Inches(0.72), rp_w, Inches(0.8))
    p = tb_rp_title.text_frame.paragraphs[0]
    _run(p, "Éléments clés", FONT_TITLE, Pt(26), True, C["turquoise_clair"])

    # Turquoise line
    _rect(slide, rp_x, Inches(1.58), rp_w - Inches(0.15), Inches(0.04),
          C["turquoise_clair"])

    # Right panel items
    rp_items = [
        ("→", "Résultat ou indicateur clé 1"),
        ("→", "Résultat ou indicateur clé 2"),
        ("→", "Résultat ou indicateur clé 3"),
        ("→", "Résultat ou indicateur clé 4"),
    ]
    for i, (icon, text) in enumerate(rp_items):
        y = Inches(1.78) + i * Inches(1.1)
        tb = _textbox(slide, rp_x, y, rp_w, Inches(0.92))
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

    # Top accent
    _rect(slide, split, 0, W - split, Inches(0.07), C["turquoise_clair"])

    # Left: title
    tb_title = _textbox(slide, Inches(0.4), Inches(0.35),
                        split - Inches(0.52), Inches(0.9))
    tf = tb_title.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    _run(p, "Titre de section", FONT_TITLE, Pt(30), True, C["blanc"])

    # Turquoise underline
    _rect(slide, Inches(0.4), Inches(1.3), split - Inches(0.52), Inches(0.05),
          C["turquoise_clair"])

    # Left: body text
    tb_body = _textbox(slide, Inches(0.4), Inches(1.45),
                       split - Inches(0.52), H - Inches(4.0))
    tf = tb_body.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    _run(p,
         "Description détaillée du contexte ou de la problématique abordée dans cette section.",
         FONT_BODY, Pt(16), False, C["blanc"])

    # Left: photo placeholder (dark context)
    ph_top = H - Inches(2.95)
    _photo_placeholder(slide, Inches(0.4), ph_top,
                       split - Inches(0.52), Inches(2.35), dark=True)

    # Right: numbered steps
    steps = [
        ("01", "Titre étape 1",
         "Description concise de la première étape du processus ou de la méthodologie."),
        ("02", "Titre étape 2",
         "Description concise de la deuxième étape avec les éléments clés."),
        ("03", "Titre étape 3",
         "Description concise de la troisième étape et ses livrables."),
    ]
    rp_x = split + Inches(0.5)
    rp_w = W - split - Inches(0.65)
    step_h = (H - Inches(1.1)) / len(steps)

    for i, (num, title, body) in enumerate(steps):
        y = Inches(0.65) + i * step_h
        # Big yellow number
        tb_num = _textbox(slide, rp_x, y, Inches(1.4), Inches(1.3))
        p = tb_num.text_frame.paragraphs[0]
        _run(p, num, FONT_TITLE, Pt(64), True, C["jaune"])
        # Step title
        tb_st = _textbox(slide, rp_x + Inches(1.5), y + Inches(0.18),
                         rp_w - Inches(1.5), Inches(0.55))
        p = tb_st.text_frame.paragraphs[0]
        _run(p, title, FONT_BODY, Pt(19), True, C["vert_bleu_doux"])
        # Step body
        tb_sb = _textbox(slide, rp_x + Inches(1.5), y + Inches(0.76),
                         rp_w - Inches(1.5), Inches(0.85))
        tf = tb_sb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        _run(p, body, FONT_BODY, Pt(14), False, C["bleu_profond"])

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

    # Left accent bar
    _rect(slide, 0, 0, Inches(0.12), H, C["bleu_profond"])

    # Title + subtitle
    tb_title = _textbox(slide, Inches(0.5), Inches(0.25),
                        W - Inches(0.9), Inches(0.88))
    p = tb_title.text_frame.paragraphs[0]
    _run(p, "Titre de la slide", FONT_TITLE, Pt(44), True, C["bleu_profond"])

    _rect(slide, Inches(0.5), Inches(1.18), W - Inches(0.9), Inches(0.04),
          C["turquoise_clair"])

    card_gap  = Inches(0.28)
    card_w    = (W - Inches(1.28) - card_gap) / 2
    card_h    = (H - Inches(2.08) - card_gap) / 2
    icon_h    = Inches(0.62)
    body_h    = card_h - icon_h

    cards = [
        ("Une démarche d'écoute",
         "Des études réalisées en co-construction avec chaque client et qui répondent à des besoins tout au long du projet"),
        ("Un centre d'enquêtes",
         "Des enquêteurs spécialisés dans le recueil d'informations et de données en milieu professionnel"),
        ("Le développement de méthodologies",
         "Des méthodes d'enquête, d'analyse et de traitement statistique éprouvées depuis 27 ans"),
        ("Des rapports clés en main",
         "Des supports et modes de restitutions adaptés (présentations, vidéos, tableaux de bord, etc.)"),
    ]

    for i, (title, body) in enumerate(cards):
        col = i % 2
        row = i // 2
        cx = Inches(0.5) + col * (card_w + card_gap)
        cy = Inches(1.32) + row * (card_h + card_gap)

        # Icon zone
        _rect(slide, cx, cy, icon_h, icon_h, RGBColor(0xd0, 0xf5, 0xf8))
        # Black title banner
        _rect(slide, cx + icon_h, cy, card_w - icon_h, icon_h, C["bleu_profond"])

        # Title text
        tb_ct = _textbox(slide, cx + icon_h + Inches(0.1),
                         cy + Inches(0.08),
                         card_w - icon_h - Inches(0.15), icon_h - Inches(0.1))
        tf = tb_ct.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        _run(p, title, FONT_BODY, Pt(13), True, C["turquoise_clair"])

        # Body zone
        _rect(slide, cx, cy + icon_h, card_w, body_h, C["blanc"])
        # Border
        border = slide.shapes.add_shape(1, cx, cy, card_w, card_h)
        border.fill.background()
        border.line.color.rgb = RGBColor(0xd0, 0xd8, 0xf0)
        border.line.width = Pt(0.75)

        # Body text
        tb_cb = _textbox(slide, cx + Inches(0.12), cy + icon_h + Inches(0.1),
                         card_w - Inches(0.22), body_h - Inches(0.14))
        tf = tb_cb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        _run(p, body, FONT_BODY, Pt(12), False, C["bleu_profond"])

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

    # Left accent bar
    _rect(slide, 0, 0, Inches(0.12), H, C["bleu_profond"])

    # Title
    tb_title = _textbox(slide, Inches(0.5), Inches(0.25),
                        W - Inches(0.9), Inches(0.82))
    p = tb_title.text_frame.paragraphs[0]
    _run(p, "Titre du graphique", FONT_TITLE, Pt(40), True, C["bleu_profond"])

    # Turquoise line
    _rect(slide, Inches(0.5), Inches(1.1), W - Inches(0.9), Inches(0.05),
          C["turquoise_clair"])

    # Source note (bottom left)
    tb_src = _textbox(slide, Inches(0.5), H - Inches(0.52),
                      W - Inches(1.5), Inches(0.4))
    p = tb_src.text_frame.paragraphs[0]
    _run(p, "Source : Xerfi | Données XXXX", FONT_BODY, Pt(11), False,
         C["bleu_profond"], italic=True)

    # Bar chart
    chart_data = ChartData()
    chart_data.categories = ["2020", "2021", "2022", "2023", "2024"]
    chart_data.add_series("Série A", (42, 56, 61, 58, 74))
    chart_data.add_series("Série B", (28, 34, 38, 44, 51))
    chart_data.add_series("Série C", (15, 18, 22, 19, 27))

    chart_left   = Inches(0.5)
    chart_top    = Inches(1.2)
    chart_width  = W - Inches(1.0)
    chart_height = H - Inches(2.1)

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
        for tag in ("a:solidFill", "a:gradFill", "a:pattFill", "a:noFill"):
            for el in spPr.findall(qn(tag)):
                spPr.remove(el)
        solid = etree.SubElement(spPr, qn("a:solidFill"))
        srgb  = etree.SubElement(solid, qn("a:srgbClr"))
        srgb.set("val", hex6.upper())

    series_colors = [str(CHART_COLORS[0]), str(CHART_COLORS[1]), str(CHART_COLORS[2])]
    for i, series in enumerate(chart.series):
        _set_series_color(series, series_colors[i % len(series_colors)])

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

    split = W * 0.44

    # Left: white
    _rect(slide, 0, 0, split, H, C["blanc"])

    # Right: deep navy (bleu profond)
    _rect(slide, split, 0, W - split, H, C["bleu_profond"])

    # Right: top turquoise accent
    _rect(slide, split, 0, W - split, Inches(0.07), C["turquoise_clair"])

    # Left accent bar
    _rect(slide, 0, 0, Inches(0.12), H, C["bleu_vif"])

    # Left: title
    tb_title = _textbox(slide, Inches(0.4), Inches(0.35),
                        split - Inches(0.55), Inches(0.75))
    p = tb_title.text_frame.paragraphs[0]
    _run(p, "Votre contact", FONT_TITLE, Pt(36), True, C["bleu_profond"])

    # Left: photo placeholder with bleu_vif left border
    ph_left = Inches(0.4)
    ph_top  = Inches(1.2)
    ph_w    = split - Inches(1.0)
    ph_h    = Inches(2.55)
    _rect(slide, ph_left, ph_top, Inches(0.09), ph_h, C["bleu_vif"])
    _photo_placeholder(slide, ph_left + Inches(0.09), ph_top,
                       ph_w - Inches(0.09), ph_h)

    # Contact info
    info_top = ph_top + ph_h + Inches(0.28)
    tb_name = _textbox(slide, ph_left, info_top,
                       split - Inches(0.55), Inches(0.55))
    p = tb_name.text_frame.paragraphs[0]
    _run(p, "Prénom Nom", FONT_BODY, Pt(21), True, C["turquoise_clair"])

    tb_role = _textbox(slide, ph_left, info_top + Inches(0.5),
                       split - Inches(0.55), Inches(0.42))
    p = tb_role.text_frame.paragraphs[0]
    _run(p, "Titre & fonction", FONT_BODY, Pt(16), True, C["bleu_profond"])

    tb_email = _textbox(slide, ph_left, info_top + Inches(0.95),
                        split - Inches(0.55), Inches(0.38))
    p = tb_email.text_frame.paragraphs[0]
    _run(p, "prenom.nom@xerfi.fr", FONT_BODY, Pt(15), False, C["bleu_vif"])

    # Right: XERFI logo large block
    logo_w = Inches(3.0)
    logo_h = Inches(0.88)
    logo_left = split + (W - split - logo_w) / 2
    logo_top  = H / 2 - logo_h - Inches(0.4)

    logo_bg = _rect(slide, logo_left, logo_top, logo_w, logo_h, C["noir"])
    tf = logo_bg.text_frame
    tf.margin_top   = Inches(0.17)
    tf.margin_left  = Inches(0.12)
    tf.margin_right = Inches(0.12)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _run(p, "XERFI", FONT_TITLE, Pt(42), True, C["turquoise_clair"])

    # Turquoise separator
    sep_top = logo_top + logo_h + Inches(0.22)
    _rect(slide, logo_left + Inches(0.3), sep_top,
          logo_w - Inches(0.6), Inches(0.04), C["turquoise_clair"])

    # Tagline
    tb_tag = _textbox(slide, split + Inches(0.35), sep_top + Inches(0.12),
                      W - split - Inches(0.5), Inches(0.6))
    tf = tb_tag.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _run(p, "Where insight drives action", FONT_BODY, Pt(18), False, C["blanc"])

    # Right: turquoise accent band bottom
    _rect(slide, split, H - Inches(0.42), W - split, Inches(0.42),
          C["turquoise_clair"])
    tb_site = _textbox(slide, split + Inches(0.3), H - Inches(0.38),
                       W - split - Inches(0.5), Inches(0.34))
    p = tb_site.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _run(p, "www.xerfi.com", FONT_BODY, Pt(13), False, C["bleu_profond"])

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
