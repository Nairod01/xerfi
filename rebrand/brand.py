"""XERFI brand constants — single source of truth."""
import colorsys
from pptx.util import Pt, Inches, Emu, Cm
from pptx.dml.color import RGBColor

# ---------------------------------------------------------------------------
# Palette
# ---------------------------------------------------------------------------

# Raw hex values (no leading #)
HEX = {
    "bleu_profond":    "19256f",
    "bleu_vif":        "0157bd",
    "turquoise_clair": "40d3e2",
    "vert_bleu_doux":  "43d1a1",
    "vert_menthe":     "80ED99",
    "jaune":           "f8b700",
    "orange":          "ff6e26",
    "bleu_lagon":      "6efced",
    "blanc":           "ffffff",
    "noir":            "000000",
}

# RGBColor objects
C = {k: RGBColor.from_string(v) for k, v in HEX.items()}

# Ordered chart series palette
CHART_COLORS = [
    C["bleu_vif"],
    C["turquoise_clair"],
    C["vert_bleu_doux"],
    C["vert_menthe"],
    C["jaune"],
    C["orange"],
    C["bleu_profond"],
    C["bleu_lagon"],
]

# ---------------------------------------------------------------------------
# Typography
# ---------------------------------------------------------------------------
FONT_TITLE = "Red Hat Display"
FONT_BODY  = "Inter"

TITLE_SIZE = Pt(50)
BODY_SIZE  = Pt(20)
SMALL_SIZE = Pt(18)

# ---------------------------------------------------------------------------
# Slide dimensions (16:9 widescreen)
# ---------------------------------------------------------------------------
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

# ---------------------------------------------------------------------------
# Logo
# ---------------------------------------------------------------------------
LOGO_W = Inches(0.8)
LOGO_H = Inches(0.65)
LOGO_MARGIN = Inches(0.2)

# Safe content area: 12.91 mm from every edge
CONTENT_MARGIN = Cm(1.291)

# ---------------------------------------------------------------------------
# Color classification helpers
# ---------------------------------------------------------------------------

def _hex_to_rgb(hex_str: str) -> tuple:
    h = hex_str.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _rgb_to_hls(r, g, b) -> tuple:
    return colorsys.rgb_to_hls(r / 255, g / 255, b / 255)


# Brand colors as (R, G, B) tuples for distance math
_BRAND_RGB = {k: _hex_to_rgb(v) for k, v in HEX.items()
              if k not in ("blanc", "noir")}


def _euclidean(c1, c2) -> float:
    return sum((a - b) ** 2 for a, b in zip(c1, c2)) ** 0.5


def closest_brand_fill(r: int, g: int, b: int) -> RGBColor:
    """Map any RGB fill color strictly to the XERFI palette."""
    h, l, s = _rgb_to_hls(r, g, b)
    hue_deg = h * 360

    # Near-white → white
    if l > 0.85:
        return C["blanc"]
    # Near-black (low sat) → black (logo background)
    if l < 0.15 and s < 0.15:
        return C["noir"]
    # Dark fills → bleu profond
    if l < 0.35:
        return C["bleu_profond"]
    # Hue-based bucketing
    if 200 <= hue_deg <= 265:
        return C["bleu_vif"]
    if 170 <= hue_deg < 200:
        return C["turquoise_clair"]
    if 130 <= hue_deg < 170:
        return C["vert_bleu_doux"]
    if 40 <= hue_deg <= 70:
        return C["jaune"]
    if 15 <= hue_deg < 40:
        return C["orange"]

    # Fallback: Euclidean distance in RGB space
    rgb = (r, g, b)
    closest = min(_BRAND_RGB.items(), key=lambda kv: _euclidean(rgb, kv[1]))
    return C[closest[0]]


def closest_brand_text(r: int, g: int, b: int) -> RGBColor:
    """Map any RGB text color strictly to the XERFI palette (3 buckets)."""
    _, l, _ = _rgb_to_hls(r, g, b)
    if l > 0.70:
        return C["blanc"]
    if l < 0.40:
        return C["bleu_profond"]
    return C["turquoise_clair"]
