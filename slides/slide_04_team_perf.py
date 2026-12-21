"""slide_04_team_perf.py — ส่วนที่ 4 (Performance พนักงานทีมหลัก — 1 หน้าต่อ 1 ทีม)
คุมโทนสีและเลย์เอาต์สไตล์เดียวกับส่วนที่ 3 (ทันสมัย สวยงาม อ่านง่าย)
"""
from __future__ import annotations

from pathlib import Path
from typing import Any

from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

from charts_teams import make_team_mix_chart, make_team_prod_chart
from slides.slide_03_qc_section import (
    BORDER,
    BLUE_BG,
    CORAL,
    CORAL_BG,
    CORAL_BORDER,
    NAVY,
    NAVY_LIGHT,
    SAGE,
    SAGE_BG,
    TEAL,
    TEAL_BG,
    TEAL_BORDER,
    TEXT_DARK,
    TEXT_MUTED,
    WHITE,
    _add_kpi_card,
    _add_rect,
    _add_text,
    _apply_header,
    _set_dual_font,
)


def build_team_perf_slide(
    prs,
    team_data: dict[str, Any],
    team_name: str,
    tmp_dir: str | Path,
):
    """Append 1 clean executive slide summarizing one team's monthly performance."""
    tmp_dir = Path(tmp_dir)
    tmp_dir.mkdir(parents=True, exist_ok=True)
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]

    members = sorted(team_data["current"][team_name], key=lambda m: m["prod_day"], reverse=True)
    prev_members = team_data["previous"].get(team_name, [])
    month_th = team_data["month_th"]
    n_people = len(members)

    tot_work = sum(m["total"] for m in members)
    tot_days = sum(m["work_days"] for m in members)
    avg_prod = (tot_work / tot_days) if tot_days > 0 else 0.0
    tot_qc_err = sum(m["qc_err"] for m in members)
    tot_qc_tol = sum(m["qc_tol"] for m in members)
    avg_days = (tot_days / n_people) if n_people > 0 else 0.0

    # Subtle MoM delta for Total Work
    prev_tot = sum(m["total"] for m in prev_members) if prev_members else 0.0
    if prev_tot > 0:
        diff = tot_work - prev_tot
        pct = (diff / prev_tot) * 100.0
        tot_sub = f"{'เพิ่มขึ้น' if diff >= 0 else 'ลดลง'} {abs(int(round(diff))):,} จากเดือนก่อน ({abs(pct):.1f}%)"
    else:
        tot_sub = "ยอดงานทั้งหมด (ไม่รวมยอดผิด QC)"

    slide = prs.slides.add_slide(blank_layout)
    _apply_header(
        slide,
        badge_text=f"ส่วนที่ 4  |  Performance {team_name}",
        title_text=f"Performance {team_name} — รายงานประจำเดือน{month_th}",
        subtitle_text=f"สมาชิกทั้งหมด {n_people} คน  |  ข้อมูลจากชีตพนักงานทีมหลัก (ไม่รวมยอดผิด QC ในยอดรวม)",
        footer_text="*งานอื่น ๆ = LOG + TXN Manual + CCTV (Audit) + Temp สอบถาม + รถขบวนเสด็จ",
    )

    # ------------------------------------------------------------------
    # Top KPI Row: 4 Clean Cards (no cluttered corner badges)
    # ------------------------------------------------------------------
    kpis = [
        ("ยอดงานรวมทั้งทีม (Total)", f"{int(round(tot_work)):,}", tot_sub, NAVY, WHITE, BORDER, NAVY),
        ("ยอดงานเฉลี่ยต่อวัน (Product / Day)", f"{avg_prod:,.0f}", "รายการต่อวันทำงาน (รวมทั้งทีม)", TEAL, TEAL_BG, TEAL_BORDER, TEAL),
        ("ยอดผิด QC (ไม่อนุโลม)", f"{int(round(tot_qc_err)):,}", "รายการที่ไม่อนุโลม", CORAL, CORAL_BG, CORAL_BORDER, CORAL),
        ("ยอดผิด QC (อนุโลม)", f"{int(round(tot_qc_tol)):,}", "รายการที่อนุโลมได้", RGBColor(0x6B, 0x8F, 0x87), SAGE_BG, SAGE, TEXT_DARK),
    ]
    cw, cgap, sx = 4.46, 0.24, 0.72
    for i, (lbl, val, sub, acc, bgc, bdr, vc) in enumerate(kpis):
        _add_kpi_card(slide, sx + i * (cw + cgap), 2.34, cw, 1.54, "", lbl, val, sub, acc, bgc, bdr, vc)

    # ------------------------------------------------------------------
    # Middle Row: Two Side-by-Side Modern Charts
    # ------------------------------------------------------------------
    chart_y, chart_h, chart_w = 4.08, 3.68, 9.14

    # Left: Product/Day Ranking
    _add_rect(slide, 0.72, chart_y, chart_w, chart_h, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.06)
    _add_rect(slide, 0.98, chart_y + 0.18, 0.12, 0.34, fill=TEAL, rounded=True, radius=0.45)
    _add_text(slide, 1.20, chart_y + 0.14, 8.2, 0.40, "จัดอันดับผลิตภาพต่อวัน (Product / Day)",
              size=15.5, bold=True, color=NAVY)
    prod_png = tmp_dir / f"{team_name}_{team_data['target_month']}_prod.png"
    make_team_prod_chart(members, prod_png)
    slide.shapes.add_picture(str(prod_png), Inches(0.92), Inches(chart_y + 0.58), height=Inches(2.96))

    # Right: Workload Mix Stacked Bar
    rx = 10.14
    _add_rect(slide, rx, chart_y, chart_w, chart_h, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.06)
    _add_rect(slide, rx + 0.26, chart_y + 0.18, 0.12, 0.34, fill=NAVY, rounded=True, radius=0.45)
    _add_text(slide, rx + 0.48, chart_y + 0.14, 8.2, 0.40, "สัดส่วนปริมาณงานรายบุคคล (แยกประเภทงาน)",
              size=15.5, bold=True, color=NAVY)
    mix_png = tmp_dir / f"{team_name}_{team_data['target_month']}_mix.png"
    make_team_mix_chart(members, mix_png)
    slide.shapes.add_picture(str(mix_png), Inches(rx + 0.20), Inches(chart_y + 0.58), height=Inches(2.96))

    # ------------------------------------------------------------------
    # Bottom Row: Clean Full-Width Member Detail Table
    # ------------------------------------------------------------------
    tbl_card_y, tbl_card_h = 7.94, 2.66
    _add_rect(slide, 0.72, tbl_card_y, 18.56, tbl_card_h, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)

    n_rows = n_people + 2  # header + members + total row
    headers = ["พนักงาน", "MLPR", "MNPR", "Reconfirm", "งานอื่น ๆ*", "Total", "วันทำงาน", "Product/Day", "QC ผิด", "อนุโลม"]
    col_widths = [2.60, 1.85, 1.70, 1.70, 1.65, 1.90, 1.55, 1.95, 1.55, 1.55]

    tbl_h = min(2.26, 0.40 + (n_rows - 1) * 0.36)
    tbl_sh = slide.shapes.add_table(n_rows, len(headers), Inches(1.02), Inches(tbl_card_y + 0.18),
                                    Inches(sum(col_widths)), Inches(tbl_h))
    tbl = tbl_sh.table
    for ci, cw_i in enumerate(col_widths):
        tbl.columns[ci].width = Inches(cw_i)

    # Header row
    for ci, h in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = h
        _set_dual_font(r, size=11.5, bold=True, color=WHITE)

    # Data rows
    for ri, m in enumerate(members, start=1):
        bg_row = WHITE if ri % 2 == 1 else SAGE_BG
        row_vals = [
            m["nickname"],
            f"{int(round(m['mlpr'])):,}",
            f"{int(round(m['mnpr'])):,}",
            f"{int(round(m['reconfirm'])):,}",
            f"{int(round(m['others'])):,}",
            f"{int(round(m['total'])):,}",
            f"{int(round(m['work_days']))}",
            f"{m['prod_day']:,.0f}",
            f"{int(round(m['qc_err'])):,}",
            f"{int(round(m['qc_tol'])):,}",
        ]
        for ci, txt in enumerate(row_vals):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_row
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = txt
            col_color = TEXT_DARK
            if ci == 8 and m["qc_err"] > 0:
                col_color = CORAL
            elif ci == 7 and ri == 1:
                col_color = TEAL
            _set_dual_font(r, size=11, bold=(ci in (0, 5, 7)), color=col_color)

    # Summary Total row
    sum_row_idx = n_rows - 1
    sum_vals = [
        f"รวม / เฉลี่ย ({n_people} คน)",
        f"{int(round(sum(m['mlpr'] for m in members))):,}",
        f"{int(round(sum(m['mnpr'] for m in members))):,}",
        f"{int(round(sum(m['reconfirm'] for m in members))):,}",
        f"{int(round(sum(m['others'] for m in members))):,}",
        f"{int(round(tot_work)):,}",
        "",
        f"{avg_prod:,.0f}",
        f"{int(round(tot_qc_err)):,}",
        f"{int(round(tot_qc_tol)):,}",
    ]
    for ci, txt in enumerate(sum_vals):
        cell = tbl.cell(sum_row_idx, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = BLUE_BG
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = txt
        _set_dual_font(r, size=11, bold=True, color=NAVY)

    _add_text(slide, 16.5, 10.74, 2.75, 0.34, f"Performance | {team_name}",
              size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)
    return slide
