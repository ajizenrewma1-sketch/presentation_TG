"""animations.py — Smooth slide-level OOXML transitions only (instant back/forward navigation & unified slide entry)."""
from __future__ import annotations

from lxml import etree
from pptx.slide import Slide

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


def _p(tag: str) -> str:
    return f"{{{P_NS}}}{tag}"


def remove_slide_timing(slide: Slide) -> None:
    """Remove any per-shape <p:timing> animation sequence so every element appears together and back/prev works instantly."""
    sld = slide._element
    for old in sld.findall(_p("timing")):
        sld.remove(old)


def add_slide_transition(slide: Slide, kind: str = "push", speed: str = "med", direction: str = "l") -> None:
    """Attach a smooth OOXML slide transition (supported by PowerPoint, Keynote, Google Slides)."""
    sld = slide._element
    for old in sld.findall(_p("transition")):
        sld.remove(old)

    trans = etree.Element(_p("transition"), spd=speed, advClick="1")
    if kind == "push":
        etree.SubElement(trans, _p("push"), dir=direction)
    elif kind == "wipe":
        etree.SubElement(trans, _p("wipe"), dir=direction)
    else:
        etree.SubElement(trans, _p("fade"), thruBlk="0")

    sld.append(trans)


def apply_auto_slide_animation(slide: Slide, transition: str = "push", stagger_ms: int = 0) -> None:
    """
    Apply smooth slide-level transition ONLY (no per-shape <p:timing>).
    Ensures:
      1. All shapes, text, logos, and charts appear simultaneously as one clean frame.
      2. Pressing Previous/Back returns directly to the previous slide without getting stuck.
    """
    remove_slide_timing(slide)
    add_slide_transition(slide, kind=transition, speed="med", direction="l")
