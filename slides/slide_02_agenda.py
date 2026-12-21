"""slide_02_agenda.py — หน้าสารบัญ (Native crisp vector shapes matching หน้าที่ 2.pptx + Recording video 100%)."""
from __future__ import annotations

from pathlib import Path

from pptx.dml.color import RGBColor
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

AGENDA_TOPICS = [
    ("1", "ผลประกอบการของ QC"),
    ("2", "Performance ทีม TG และ Temp"),
    ("3", "Performance ทีม QC"),
]


def build_agenda_slide(slide: Slide, ctx: dict) -> None:
    """
    Build Slide 2 Agenda cleanly using native PowerPoint shapes so dark navy banner,
    white header text, stepped sage topic bars, numbered circles, and MF logo ALWAYS
    render cleanly in PowerPoint, Google Slides, Keynote, and LibreOffice.
    """
    month_th = ctx.get("month_th")
    if not month_th and ctx.get("month_num"):
        month_th = thai_month_name(ctx["month_num"])
    month_th = month_th or "ธันวาคม"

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

    # Top sage accent bar
    _add_rect(slide, 3.00, 1.12, 6.75, 0.86, fill=SAGE, rounded=True, radius=0.45)

    # Main dark navy rounded banner (behind 'หัวข้อการนำเสนอ' + month)
    _add_rect(slide, 2.55, 2.08, 13.60, 1.84, fill=NAVY, rounded=True, radius=0.45)

    # White floating ring top-left (matching Canva video)
    _add_circle(slide, 1.62, 0.78, 2.15, fill=WHITE)
    _add_circle(slide, 1.84, 1.00, 1.71, fill=None, line=SOFT_RING, line_pt=4.0)

    # White bold header & month subtitle cleanly INSIDE dark navy banner
    _add_text(slide, 4.18, 2.26, 9.60, 0.86, "หัวข้อการนำเสนอ", size=44.0, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    _add_text(slide, 4.18, 3.12, 9.60, 0.56, f"รายงานประจำเดือน{month_th}", size=26.0, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

    # 3 stepped agenda pill bars with navy-ringed numbered circles
    for idx, (num, topic_txt) in enumerate(AGENDA_TOPICS):
        bx = 2.65 + idx * 1.20
        by = 4.62 + idx * 1.86
        bw = 12.60
        bh = 1.32
        _add_rect(slide, bx, by, bw, bh, fill=SAGE, rounded=True, radius=0.50)

        # Navy outer circle + white inner circle + bold number
        cd = 1.44
        cx = bx - 0.16
        cy = by + (bh - cd) / 2
        _add_circle(slide, cx, cy, cd, fill=NAVY)
        _add_circle(slide, cx + 0.14, cy + 0.14, cd - 0.28, fill=WHITE)
        _add_text(slide, cx, cy, cd, cd, num, size=38.0, bold=True, color=NAVY, align=PP_ALIGN.CENTER)

        _add_text(slide, bx + 1.62, by, bw - 2.00, bh, topic_txt, size=32.0, bold=True, color=NAVY, align=PP_ALIGN.LEFT)

    # Right MF circular badge + decorative navy dots (matching หน้าที่ 2.pptx & video)
    _add_circle(slide, 13.38, 1.32, 5.46, fill=None, line=NAVY, line_pt=3.0)
    _add_circle(slide, 13.68, 1.54, 5.02, fill=NAVY)
    _add_circle(slide, 13.86, 1.72, 4.66, fill=WHITE)
    if LOGO_IMG.exists():
        slide.shapes.add_picture(str(LOGO_IMG), Inches(14.32), Inches(2.40), width=Inches(3.74))

    # Decorative navy dots around right badge
    _add_circle(slide, 15.62, 0.72, 1.48, fill=NAVY)
    _add_circle(slide, 13.78, 5.00, 0.72, fill=NAVY)
    _add_circle(slide, 13.52, 6.08, 0.36, fill=NAVY)
    _add_circle(slide, 17.78, 5.04, 1.02, fill=NAVY)
