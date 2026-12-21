"""slide_03_qc_section.py — ส่วนที่ 3 (ผลประกอบการของ QC: T+7 และ R1-R10) เวอร์ชันปรับดีไซน์ให้ทันสมัยและเป็นมิตรขึ้น
  - Slide A (1/3): แยกรายวัน (KPI 5 ใบ + กราฟมีตัวเลขกำกับทุกแท่งและทุกจุด)
  - Slide B (2/3): ย้อนหลัง 3 เดือน (กราฟ 3 เดือน + ตารางสรุป + การ์ดลูกศรกราฟแท่งเปรียบเทียบ MoM)
  - Slide C (3/3): ตัวอย่างที่อนุมัติผิด (3 ตัวอย่างเรียง 3 คอลัมน์สมดุล)
"""
from __future__ import annotations

from pathlib import Path
from typing import Any

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from charts_qc import make_3month_chart, make_daily_chart, make_trend_icon
from data_loader_mlpr import format_month_only_th, format_month_th

FONT_TH = "Noto Sans Thai"
FONT_LAT = "DejaVu Sans"

# Softer, friendlier modern palette rooted in Cover/Agenda Navy & Sage
NAVY = RGBColor(0x28, 0x42, 0x72)
NAVY_LIGHT = RGBColor(0x3B, 0x5D, 0x99)
NAVY_DARK = RGBColor(0x18, 0x29, 0x4A)
SAGE = RGBColor(0xC2, 0xD6, 0xD0)
SAGE_BG = RGBColor(0xEC, 0xF4, 0xF2)
BG_SOFT = RGBColor(0xF3, 0xF6, 0xFA)
DECO_CIRCLE_1 = RGBColor(0xE3, 0xEC, 0xF5)
DECO_CIRCLE_2 = RGBColor(0xE2, 0xF0, 0xEC)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BORDER = RGBColor(0xDC, 0xE5, 0xEF)
TEXT_DARK = RGBColor(0x1E, 0x2F, 0x4F)
TEXT_MUTED = RGBColor(0x64, 0x74, 0x8B)
CORAL = RGBColor(0xE1, 0x4D, 0x43)
CORAL_BG = RGBColor(0xFE, 0xF1, 0xF0)
CORAL_BORDER = RGBColor(0xF5, 0xC2, 0xBE)
TEAL = RGBColor(0x18, 0xA0, 0x8C)
TEAL_BG = RGBColor(0xEA, 0xF8, 0xF6)
TEAL_BORDER = RGBColor(0xB8, 0xE5, 0xDE)
GREEN = RGBColor(0x16, 0xA3, 0x4A)
GREEN_BG = RGBColor(0xEC, 0xFD, 0xF3)
GREEN_BORDER = RGBColor(0xBB, 0xF7, 0xD0)
BLUE_BG = RGBColor(0xEE, 0xF4, 0xFC)

ASSETS_DIR = Path(__file__).resolve().parent.parent / "assets"
LOGO_PATH = ASSETS_DIR / "image5.png"



def get_accuracy_target(topic_code: str) -> float:
    """Return target % for a given QC topic: T+7 & R1 = 99.50%, others = 85.00%."""
    return 99.50 if topic_code.strip().upper() in ("T+7", "R1") else 85.00


def _clear_shadow(shape):
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    for old_eff in spPr.findall(qn("a:effectLst")):
        spPr.remove(old_eff)
    spPr.append(parse_xml('<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'))


def _set_dual_font(run, size: float, bold: bool = False, color: RGBColor = TEXT_DARK):
    run.font.name = FONT_LAT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:cs", "a:ea"):
        el = rPr.find(qn(tag))
        if el is not None:
            rPr.remove(el)
    rPr.append(parse_xml(f'<a:cs xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="{FONT_TH}"/>'))


def _add_rect(slide, left, top, width, height, fill=WHITE, line=None, line_pt=1.0, rounded=True, radius=0.09):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    if rounded:
        sh.adjustments[0] = radius
    if fill is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    else:
        sh.fill.background()
    if line is not None:
        sh.line.color.rgb = line
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    _clear_shadow(sh)
    return sh


def _add_circle(slide, left, top, diameter, fill=WHITE, line=None, line_pt=1.0):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(left), Inches(top), Inches(diameter), Inches(diameter))
    if fill is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    else:
        sh.fill.background()
    if line is not None:
        sh.line.color.rgb = line
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    _clear_shadow(sh)
    return sh


def _add_text(slide, left, top, width, height, text, size=18, bold=False, color=TEXT_DARK,
              align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    _set_dual_font(r, size=size, bold=bold, color=color)
    return tb


def _apply_header(slide, badge_text: str, title_text: str, subtitle_text: str, footer_text: str = "MLPR Monthly Report  |  ผลประกอบการของ QC"):
    """Friendly modern header with soft decorative circles & rounded Navy/Sage pills."""
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = BG_SOFT

    # Soft decorative background bubbles (non-distracting modern flair)
    _add_circle(slide, 16.8, -1.6, 5.2, fill=DECO_CIRCLE_1)
    _add_circle(slide, -1.2, 8.6, 4.0, fill=DECO_CIRCLE_2)
    _add_circle(slide, 18.2, 9.1, 2.8, fill=DECO_CIRCLE_1)

    # Top accent pill bar
    _add_rect(slide, 0.72, 0.42, 4.55, 0.48, fill=SAGE, rounded=True, radius=0.45)
    _add_text(slide, 0.72, 0.42, 4.55, 0.48, badge_text, size=14, bold=True,
              color=NAVY_DARK, align=PP_ALIGN.CENTER)

    # Main rounded Navy header banner
    _add_rect(slide, 0.72, 0.98, 16.45, 1.18, fill=NAVY, rounded=True, radius=0.16)
    _add_rect(slide, 0.96, 1.18, 0.14, 0.78, fill=SAGE, rounded=True, radius=0.45)
    _add_text(slide, 1.24, 1.05, 15.6, 0.62, title_text, size=27, bold=True, color=WHITE)
    _add_text(slide, 1.24, 1.66, 15.6, 0.38, subtitle_text, size=14.5, color=RGBColor(0xDE, 0xE7, 0xF5))

    # Right MF Logo circular badge with double ring feel
    _add_circle(slide, 17.50, 0.40, 1.84, fill=WHITE, line=SAGE, line_pt=4.0)
    _add_circle(slide, 17.60, 0.50, 1.64, fill=WHITE, line=NAVY, line_pt=2.5)
    if LOGO_PATH.exists():
        slide.shapes.add_picture(str(LOGO_PATH), Inches(17.80), Inches(0.70), width=Inches(1.24))

    # Footer
    _add_text(slide, 0.72, 10.74, 14.0, 0.34, footer_text,
              size=11, color=TEXT_MUTED)


def _add_kpi_card(slide, left, top, width, height, tag_text: str, label: str, value: str, sub: str = "",
                  accent=NAVY, bg_color=WHITE, border_color=BORDER, value_color=NAVY):
    _add_rect(slide, left, top, width, height, fill=bg_color, line=border_color, line_pt=1.3, rounded=True, radius=0.12)
    # Top color accent strip
    _add_rect(slide, left + 0.24, top + 0.14, width - 0.48, 0.08, fill=accent, rounded=True, radius=0.45)
    if tag_text:
        pill_w = 1.05 if len(tag_text) >= 5 else 0.92
        _add_rect(slide, left + width - pill_w - 0.24, top + 0.32, pill_w, 0.32, fill=accent, rounded=True, radius=0.45)
        _add_text(slide, left + width - pill_w - 0.24, top + 0.32, pill_w, 0.32, tag_text,
                  size=10.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        label_w = width - pill_w - 0.56
    else:
        label_w = width - 0.52

    _add_text(slide, left + 0.26, top + 0.30, label_w, 0.36, label,
              size=13.5, bold=True, color=TEXT_MUTED)
    _add_text(slide, left + 0.26, top + 0.64, width - 0.52, 0.58, value,
              size=30, bold=True, color=value_color)
    if sub:
        _add_text(slide, left + 0.26, top + 1.22, width - 0.52, 0.30, sub,
                  size=12, color=TEXT_MUTED)


def build_qc_topic_slides(
    prs,
    qc_data: dict[str, Any],
    topic_code: str,
    tmp_dir: str | Path,
    error_examples: list[dict[str, Any]] | None = None,
) -> list:
    """Append 3 styled slides (1/3 Daily, 2/3 3-Month Trend, 3/3 3 Error Examples) for one topic."""
    tmp_dir = Path(tmp_dir)
    tmp_dir.mkdir(parents=True, exist_ok=True)
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]

    target_ym = qc_data["target_month"]
    trend_months = qc_data["trend_months"]
    topic_desc = qc_data["topic_names"].get(topic_code, "")
    cur = qc_data["monthly_data"][target_ym][topic_code]
    month_only = format_month_only_th(target_ym)
    title_full = f"{topic_code} — {topic_desc}" if topic_desc else topic_code

    # ------------------------------------------------------------------
    # SLIDE A (1/3): แยกรายวัน (with ALL bar & line labels)
    # ------------------------------------------------------------------
    s_daily = prs.slides.add_slide(blank_layout)
    _apply_header(
        s_daily,
        badge_text="ส่วนที่ 1 / 3  |  แยกรายวัน",
        title_text=title_full,
        subtitle_text=f"สรุปผลการตรวจสอบรายวัน วันที่ 1–{cur['days'][-1]}  |  รายงานประจำเดือน{month_only}",
    )

    peak_val = max(cur["non_tol_daily"]) if cur["non_tol_daily"] else 0
    peak_day = cur["days"][cur["non_tol_daily"].index(peak_val)] if peak_val > 0 else "-"

    target_pct = get_accuracy_target(topic_code)
    acc_pct = cur["accuracy_avg"] * 100.0
    is_pass = acc_pct >= target_pct
    pass_tag = "ผ่าน" if is_pass else "ไม่ผ่าน"
    pass_accent = GREEN if is_pass else CORAL
    pass_bg = GREEN_BG if is_pass else CORAL_BG
    pass_border = GREEN_BORDER if is_pass else CORAL_BORDER
    target_str = f"{target_pct:.2f}%" if target_pct % 1 else f"{target_pct:.0f}%"

    kpis = [
        ("", "ยอดตรวจสอบ QC", f"{int(round(cur['qc_total_total'])):,}", "รายการทั้งหมดในเดือน", NAVY, WHITE, BORDER, NAVY),
        ("", "ยอดผิดไม่อนุโลม", f"{int(round(cur['non_tol_total'])):,}", f"สูงสุดวันที่ {peak_day} ({int(round(peak_val)):,})", CORAL, CORAL_BG, CORAL_BORDER, CORAL),
        ("", "ยอดผิดอนุโลม", f"{int(round(cur['tol_total'])):,}", "รายการที่อนุโลมได้", RGBColor(0x6B, 0x8F, 0x87), SAGE_BG, SAGE, TEXT_DARK),
        ("", "ยอดผิดรวม", f"{int(round(cur['err_total_total'])):,}", "ไม่อนุโลม + อนุโลม", NAVY_LIGHT, BLUE_BG, BORDER, NAVY),
        (pass_tag, "% ความถูกต้อง", f"{acc_pct:.2f}%", f"เป้าหมาย (Target) >= {target_str}", pass_accent, pass_bg, pass_border, pass_accent),
    ]
    card_w, gap, start_x = 3.55, 0.21, 0.72
    for idx, (tag, lbl, val, sub, acc, bgc, bdr, vc) in enumerate(kpis):
        _add_kpi_card(s_daily, start_x + idx * (card_w + gap), 2.38, card_w, 1.62, tag, lbl, val, sub, acc, bgc, bdr, vc)

    # Chart card
    _add_rect(s_daily, 0.72, 4.22, 18.56, 6.32, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)
    _add_rect(s_daily, 1.00, 4.44, 0.12, 0.36, fill=TEAL, rounded=True, radius=0.45)
    _add_text(s_daily, 1.24, 4.40, 14.0, 0.42,
              f"แนวโน้มยอดผิดรายวัน และ % ความถูกต้อง — {topic_code} ({format_month_th(target_ym)})",
              size=17, bold=True, color=NAVY)
    daily_png = tmp_dir / f"{topic_code}_{target_ym}_daily.png"
    make_daily_chart(cur["days"], cur["non_tol_daily"], cur["tol_daily"], cur["accuracy_daily"], daily_png, topic_code)
    s_daily.shapes.add_picture(str(daily_png), Inches(0.86), Inches(4.84), width=Inches(18.28))
    _add_text(s_daily, 16.5, 10.74, 2.75, 0.34, f"{topic_code} | รายวัน", size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)

    # ------------------------------------------------------------------
    # SLIDE B (2/3): ย้อนหลัง 3 เดือน (with visual bar + zigzag arrow card)
    # ------------------------------------------------------------------
    s_trend = prs.slides.add_slide(blank_layout)
    m_labels_short = [format_month_th(m, short=True) for m in trend_months]
    _apply_header(
        s_trend,
        badge_text="ส่วนที่ 2 / 3  |  ย้อนหลัง 3 เดือน",
        title_text=title_full,
        subtitle_text=f"เปรียบเทียบผลประกอบการย้อนหลัง 3 เดือน ({' - '.join(m_labels_short)})",
    )

    nt_vals = [qc_data["monthly_data"][m][topic_code]["non_tol_total"] for m in trend_months]
    tl_vals = [qc_data["monthly_data"][m][topic_code]["tol_total"] for m in trend_months]
    qc_vals = [qc_data["monthly_data"][m][topic_code]["qc_total_total"] for m in trend_months]
    err_vals = [qc_data["monthly_data"][m][topic_code]["err_total_total"] for m in trend_months]
    acc_vals = [qc_data["monthly_data"][m][topic_code]["accuracy_avg"] for m in trend_months]

    # Left: Chart container
    _add_rect(s_trend, 0.72, 2.42, 11.08, 8.05, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)
    _add_rect(s_trend, 1.00, 2.68, 0.12, 0.36, fill=NAVY, rounded=True, radius=0.45)
    _add_text(s_trend, 1.24, 2.64, 10.2, 0.44, "กราฟเปรียบเทียบยอดผิดและ % ความถูกต้อง (3 เดือน)",
              size=18, bold=True, color=NAVY)
    trend_png = tmp_dir / f"{topic_code}_{target_ym}_3m.png"
    make_3month_chart(m_labels_short, nt_vals, tl_vals, acc_vals, trend_png)
    s_trend.shapes.add_picture(str(trend_png), Inches(0.95), Inches(3.26), width=Inches(10.60))

    # Right top: Summary Table
    _add_rect(s_trend, 12.10, 2.42, 7.18, 4.92, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.06)
    _add_rect(s_trend, 12.38, 2.68, 0.12, 0.36, fill=SAGE, rounded=True, radius=0.45)
    _add_text(s_trend, 12.60, 2.64, 6.4, 0.44, "ตารางสรุปตัวเลขย้อนหลัง", size=18, bold=True, color=NAVY)

    n_cols = 2 + len(trend_months)
    tbl_shape = s_trend.shapes.add_table(6, n_cols, Inches(12.36), Inches(3.28), Inches(6.66), Inches(3.75))
    tbl = tbl_shape.table
    tbl.columns[0].width = Inches(1.88)
    for c_i in range(1, n_cols - 1):
        tbl.columns[c_i].width = Inches(1.13)
    tbl.columns[n_cols - 1].width = Inches(1.39)

    headers = ["รายการ"] + m_labels_short + ["MoM"]
    for c_i, h in enumerate(headers):
        cell = tbl.cell(0, c_i)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = h
        _set_dual_font(r, size=12, bold=True, color=WHITE)

    def _mom_str(arr, is_pct=False):
        if len(arr) < 2:
            return "-"
        diff = arr[-1] - arr[-2]
        if is_pct:
            return f"{diff * 100:+.2f}%"
        return f"{int(round(diff)):+,}"

    rows_data = [
        ("ยอดตรวจ QC", [f"{int(round(v)):,}" for v in qc_vals], _mom_str(qc_vals), False),
        ("ผิดไม่อนุโลม", [f"{int(round(v)):,}" for v in nt_vals], _mom_str(nt_vals), True),
        ("ผิดอนุโลม", [f"{int(round(v)):,}" for v in tl_vals], _mom_str(tl_vals), False),
        ("ยอดผิดรวม", [f"{int(round(v)):,}" for v in err_vals], _mom_str(err_vals), True),
        ("% ความถูกต้อง", [f"{v * 100:.2f}%" for v in acc_vals], _mom_str(acc_vals, is_pct=True), False),
    ]

    for r_i, (lbl, vals, mom, invert_good) in enumerate(rows_data, start=1):
        bg_row = WHITE if r_i % 2 == 1 else SAGE_BG
        row_texts = [lbl] + vals + [mom]
        for c_i, txt in enumerate(row_texts):
            cell = tbl.cell(r_i, c_i)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_row
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = txt
            color = TEXT_DARK
            if c_i == len(row_texts) - 1 and txt not in ("-", "+0", "0"):
                is_up = txt.startswith("+")
                if invert_good:
                    color = CORAL if is_up else GREEN
                elif lbl == "% ความถูกต้อง":
                    color = GREEN if is_up else CORAL
            _set_dual_font(r, size=11.5, bold=(c_i == 0 or c_i == len(row_texts) - 1), color=color)

    # Right bottom: Visual Trend Card with Mini Bar + Arrow Icon (based on ยอดผิดรวม / err_vals)
    err_diff = err_vals[-1] - err_vals[-2] if len(err_vals) >= 2 else 0
    err_abs = abs(int(round(err_diff)))
    err_pct_abs = abs((err_diff / err_vals[-2] * 100.0)) if len(err_vals) >= 2 and err_vals[-2] > 0 else 0.0
    is_increase = err_diff > 0

    trend_color = CORAL if is_increase else GREEN
    trend_bg = CORAL_BG if is_increase else GREEN_BG
    trend_border = CORAL_BORDER if is_increase else GREEN_BORDER
    direction_word = "เพิ่มขึ้น" if is_increase else "ลดลง"

    _add_rect(s_trend, 12.10, 7.62, 7.18, 2.85, fill=trend_bg, line=trend_border, line_pt=1.8, rounded=True, radius=0.08)
    _add_rect(s_trend, 12.38, 7.86, 4.40, 0.36, fill=trend_color, rounded=True, radius=0.45)
    _add_text(s_trend, 12.38, 7.86, 4.40, 0.36,
              f"เทียบเดือนก่อน ({m_labels_short[-2]} เทียบ {m_labels_short[-1]})",
              size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    # Custom watermark-free mini bar + zigzag arrow icon
    icon_png = tmp_dir / f"trend_icon_{'up' if is_increase else 'down'}.png"
    make_trend_icon("up" if is_increase else "down", icon_png)
    s_trend.shapes.add_picture(str(icon_png), Inches(12.36), Inches(8.38), width=Inches(2.35))

    # Clear Thai readout (no raw '+' sign)
    _add_text(s_trend, 14.95, 8.38, 4.10, 0.42,
              f"ยอดผิดรวม{direction_word}",
              size=16, bold=True, color=TEXT_DARK)
    _add_text(s_trend, 14.95, 8.78, 4.10, 0.72,
              f"{err_abs:,} รายการ",
              size=34, bold=True, color=trend_color)
    _add_text(s_trend, 14.95, 9.52, 4.10, 0.42,
              f"คิดเป็น {err_pct_abs:.1f}% จากเดือนก่อน",
              size=16.5, bold=True, color=TEXT_DARK)
    _add_text(s_trend, 14.95, 9.94, 4.10, 0.34,
              f"% ความถูกต้องเดือนนี้: {acc_vals[-1]*100:.2f}%",
              size=12.5, color=TEXT_MUTED)

    _add_text(s_trend, 16.5, 10.74, 2.75, 0.34, f"{topic_code} | 3 เดือน", size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)

    # ------------------------------------------------------------------
    # SLIDE C (3/3): ตัวอย่างที่อนุมัติผิด — 3 ตัวอย่างเรียง 3 คอลัมน์สมดุล
    # ------------------------------------------------------------------
    s_ex = prs.slides.add_slide(blank_layout)
    _apply_header(
        s_ex,
        badge_text="ส่วนที่ 3 / 3  |  ตัวอย่างที่อนุมัติผิด",
        title_text=f"ตัวอย่างรายการอนุมัติผิด — {topic_code}",
        subtitle_text=f"{topic_desc}  |  รายงานประจำเดือน{month_only}",
    )

    default_examples = [
        {"title": "ตัวอย่างที่ 1", "date": "อัปโหลดรูปตัวอย่างที่ 1", "note": "ระบุสาเหตุที่อนุมัติผิด และจุดสังเกตที่ทีม QC ต้องระวัง"},
        {"title": "ตัวอย่างที่ 2", "date": "อัปโหลดรูปตัวอย่างที่ 2", "note": "ระบุสาเหตุที่อนุมัติผิด และจุดสังเกตสำคัญ"},
        {"title": "ตัวอย่างที่ 3", "date": "อัปโหลดรูปตัวอย่างที่ 3", "note": "ระบุสาเหตุที่อนุมัติผิด และแนวทางการแก้ไข/ป้องกัน"},
    ]
    examples = error_examples or default_examples
    badge_colors = [NAVY, NAVY_LIGHT, TEAL]

    slot_w, slot_gap = 5.95, 0.35
    for idx in range(3):
        ex = examples[idx] if idx < len(examples) else default_examples[idx]
        lx = 0.72 + idx * (slot_w + slot_gap)
        bc = badge_colors[idx % len(badge_colors)]

        # Card wrapper
        _add_rect(s_ex, lx, 2.48, slot_w, 7.95, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.06)
        # Colored top bar
        _add_rect(s_ex, lx + 0.24, 2.66, slot_w - 0.48, 0.10, fill=bc, rounded=True, radius=0.45)

        # Pill title badge
        _add_rect(s_ex, lx + 0.28, 2.94, 2.15, 0.46, fill=bc, rounded=True, radius=0.45)
        _add_text(s_ex, lx + 0.28, 2.94, 2.15, 0.46, ex.get("title", f"ตัวอย่างที่ {idx+1}"),
                  size=14.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        # Image frame / placeholder
        img_path = ex.get("image_path")
        img_top, img_h = 3.60, 4.45
        _add_rect(s_ex, lx + 0.28, img_top, slot_w - 0.56, img_h, fill=SAGE_BG, line=SAGE, line_pt=1.8, rounded=True, radius=0.06)
        if img_path and Path(img_path).exists():
            box_l = lx + 0.40
            box_t = img_top + 0.12
            box_w = slot_w - 0.80
            box_h = img_h - 0.24
            try:
                from PIL import Image
                with Image.open(img_path) as im:
                    iw, ih = im.size
                if iw > 0 and ih > 0:
                    scale = min(box_w / iw, box_h / ih)
                    draw_w, draw_h = iw * scale, ih * scale
                    draw_l = box_l + (box_w - draw_w) / 2.0
                    draw_t = box_t + (box_h - draw_h) / 2.0
                    s_ex.shapes.add_picture(str(img_path), Inches(draw_l), Inches(draw_t),
                                            width=Inches(draw_w), height=Inches(draw_h))
                else:
                    s_ex.shapes.add_picture(str(img_path), Inches(box_l), Inches(box_t), height=Inches(box_h))
            except Exception:
                s_ex.shapes.add_picture(str(img_path), Inches(box_l), Inches(box_t), height=Inches(box_h))
        else:
            _add_circle(s_ex, lx + slot_w / 2 - 0.52, img_top + 1.18, 1.04, fill=WHITE, line=SAGE, line_pt=2.0)
            _add_text(s_ex, lx + slot_w / 2 - 0.52, img_top + 1.18, 1.04, 1.04, f"#{idx+1}",
                      size=24, bold=True, color=bc, align=PP_ALIGN.CENTER)
            _add_text(s_ex, lx + 0.45, img_top + 2.40, slot_w - 0.90, 0.55,
                      "วางภาพตัวอย่างที่อนุมัติผิด",
                      size=17, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
            _add_text(s_ex, lx + 0.45, img_top + 2.96, slot_w - 0.90, 0.48,
                      ex.get("date", "JPG / PNG ผ่านหน้าเว็บหรือวางตรงได้"),
                      size=12.5, color=TEXT_MUTED, align=PP_ALIGN.CENTER)

        # Cause / Note box
        _add_rect(s_ex, lx + 0.28, 8.28, slot_w - 0.56, 1.85, fill=BG_SOFT, line=BORDER, line_pt=1.0, rounded=True, radius=0.08)
        _add_text(s_ex, lx + 0.46, 8.42, slot_w - 0.92, 0.36, "สาเหตุ / ข้อสังเกตสำหรับทีม",
                  size=13.5, bold=True, color=CORAL)
        _add_text(s_ex, lx + 0.46, 8.82, slot_w - 0.92, 1.12,
                  ex.get("note", "กรอกคำอธิบายข้อผิดพลาดเพิ่มเติม"),
                  size=13.5, color=TEXT_DARK, valign=MSO_ANCHOR.TOP)

    _add_text(s_ex, 16.5, 10.74, 2.75, 0.34, f"{topic_code} | ตัวอย่าง", size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)
    return [s_daily, s_trend, s_ex]