"""slide_01_cover.py — หน้าปก (Native crisp vector shapes matching หน้าแรก.pptx + Recording video 100%)."""
from __future__ import annotations

from pathlib import Path

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.slide import Slide
from pptx.util import Inches

from slides.slide_03_qc_section import _add_circle, _add_rect, _add_text, _clear_shadow
from utils_pptx import thai_month_name

ASSETS_DIR = Path(__file__).resolve().parent.parent / "assets"
BG_IMG = ASSETS_DIR / "image2.jpeg"
LOGO_IMG = ASSETS_DIR / "image5.png"

NAVY = RGBColor(0x28, 0x42, 0x72)
SAGE = RGBColor(0xC2, 0xCF, 0xCC)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SOFT_RING = RGBColor(0xE8, 0xEC, 0xEE)


def _add_round_right_banner(slide: Slide, left: float, top: float, width: float, height: float, fill: RGBColor):
    """Draw a rounded banner pill cleanly (rounded on right and left edges, never dropped by any viewer)."""
    shp = _add_rect(slide, left, top, width, height, fill=fill, rounded=True, radius=0.45)
    return shp


def build_cover_slide(slide: Slide, ctx: dict) -> None:
    """
    Build Slide 1 Cover cleanly using native PowerPoint shapes so dark navy banner,
    sage bar, white ring, decorative navy dots, and white title ALWAYS render cleanly
    in PowerPoint, Google Slides, Keynote, and LibreOffice.
    """
    kicker = ctx.get("kicker", "ผลประกอบการ")
    subtitle = ctx.get("subtitle", "ทีม TG Temp และ QC")

    month_th = ctx.get("month_th")
    if not month_th and ctx.get("month_num"):
        month_th = thai_month_name(ctx["month_num"])
    month_th = month_th or "ธันวาคม"

    # Remove any old Canva SVG freeform shapes that fail to render in LibreOffice/web viewers
    for shp in list(slide.shapes):
        el = shp._element
        el.getparent().remove(el)

    # Full-bleed architectural light background
    if BG_IMG.exists():
        pic_bg = slide.shapes.add_picture(str(BG_IMG), Inches(0), Inches(0), width=Inches(20.0), height=Inches(11.25))
        _clear_shadow(pic_bg)
    else:
        bg = slide.background.fill
        bg.solid()
        bg.fore_color.rgb = RGBColor(0xEB, 0xEE, 0xF0)

    # Top sage accent bar (behind the white ring & navy banner)
    _add_round_right_banner(slide, 5.20, 2.75, 6.90, 0.90, SAGE)

    # Main dark navy rounded banner (behind 'ผลประกอบการ')
    _add_round_right_banner(slide, 4.10, 3.74, 15.65, 1.88, NAVY)

    # Soft decorative outer circle behind left MF badge
    _add_circle(slide, 0.12, 3.42, 5.82, fill=None, line=NAVY, line_pt=3.0)
    _add_circle(slide, -0.32, 3.82, 5.65, fill=NAVY)
    _add_circle(slide, 0.18, 4.02, 5.04, fill=WHITE)

    # MF Logo centered inside white circle
    if LOGO_IMG.exists():
        slide.shapes.add_picture(str(LOGO_IMG), Inches(0.84), Inches(4.74), width=Inches(3.72))

    # Small white floating ring bridging top-left of navy banner (matching Canva video)
    _add_circle(slide, 3.80, 2.38, 2.02, fill=WHITE)
    _add_circle(slide, 4.00, 2.58, 1.62, fill=None, line=SOFT_RING, line_pt=4.0)

    # Decorative navy dots matching Canva cover composition
    _add_circle(slide, 2.08, 2.66, 0.72, fill=NAVY)
    _add_circle(slide, 2.98, 2.12, 0.28, fill=NAVY)
    _add_circle(slide, 4.86, 6.60, 0.34, fill=NAVY)
    _add_circle(slide, 1.98, 8.95, 0.42, fill=NAVY)

    # White bold main title cleanly INSIDE the dark navy banner
    _add_text(slide, 6.45, 3.92, 12.20, 1.48, kicker, size=66.0, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

    # Dark navy month subtitle below banner
    _add_text(slide, 6.45, 5.86, 12.20, 1.00, f"รายงานประจำเดือน{month_th}", size=46.0, bold=True, color=NAVY, align=PP_ALIGN.LEFT)

    # Team subtitle
    _add_text(slide, 6.45, 7.12, 10.00, 0.68, subtitle, size=29.0, bold=True, color=NAVY, align=PP_ALIGN.LEFT)
