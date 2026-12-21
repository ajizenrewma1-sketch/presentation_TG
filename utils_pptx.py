"""utils_pptx.py — Helper functions for zero-drift PPTX updates."""
from __future__ import annotations

from pptx.slide import Slide

THAI_MONTHS = {
    1: "มกราคม",
    2: "กุมภาพันธ์",
    3: "มีนาคม",
    4: "เมษายน",
    5: "พฤษภาคม",
    6: "มิถุนายน",
    7: "กรกฎาคม",
    8: "สิงหาคม",
    9: "กันยายน",
    10: "ตุลาคม",
    11: "พฤศจิกายน",
    12: "ธันวาคม",
}


def find_shape_by_name(slide: Slide, shape_name: str):
    """Find a shape on the slide matching exact name."""
    for shape in slide.shapes:
        if shape.name == shape_name:
            return shape
    return None


def replace_shape_text(slide: Slide, shape_name: str, new_text: str) -> bool:
    """Replace text inside a shape while preserving its existing font/size/color/animation XML."""
    shape = find_shape_by_name(slide, shape_name)
    if shape is None or not shape.has_text_frame:
        return False

    tf = shape.text_frame
    if not tf.paragraphs:
        return False

    p = tf.paragraphs[0]
    if p.runs:
        p.runs[0].text = new_text
        for extra_run in p.runs[1:]:
            extra_run.text = ""
    else:
        p.text = new_text

    # Clear extra paragraphs without removing formatting properties of paragraph 0
    for extra_p in tf.paragraphs[1:]:
        for r in extra_p.runs:
            r.text = ""

    return True


def thai_month_name(month_num: int) -> str:
    """Convert month number (1-12) to Thai month name."""
    return THAI_MONTHS.get(int(month_num), "")
