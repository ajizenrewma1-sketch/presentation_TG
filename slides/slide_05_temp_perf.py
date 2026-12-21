"""slide_05_temp_perf.py — ส่วนที่ 5 (พนักงาน Temp แบ่ง 3 กลุ่มตามวันทำงาน: 1-9, 10-20, 21+)
1 สไลด์ต่อ 1 กลุ่ม คุมโทนและกติกาเดียวกับส่วนที่ 4 (ไม่มีป้ายรกบน KPI, ไม่รวมวันทำงานแถวสรุป, ไม่มีคอลัมน์หมายเหตุ)
"""
from __future__ import annotations

from pathlib import Path
from typing import Any

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches

from charts_temp import make_temp_overview_charts, make_temp_prod_chart
from slides.slide_03_qc_section import (
    BLUE_BG,
    BORDER,
    CORAL,
    CORAL_BG,
    CORAL_BORDER,
    NAVY,
    NAVY_LIGHT,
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


def build_temp_group_slide(
    prs,
    temp_data: dict[str, Any],
    group_key: str,
    group_label: str,
    tmp_dir: str | Path,
):
    """Append 1 clean executive slide for one Temp workday group."""
    tmp_dir = Path(tmp_dir)
    tmp_dir.mkdir(parents=True, exist_ok=True)
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]

    members = sorted(temp_data["current"].get(group_key, []), key=lambda m: m["avg_day"], reverse=True)
    prev_members = temp_data["previous"].get(group_key, [])
    month_th = temp_data["month_th"]
    n_people = len(members)

    tot_approved = sum(m["total_approved"] for m in members)
    tot_days = sum(m["work_days"] for m in members)
    avg_day_grp = (tot_approved / tot_days) if tot_days > 0 else 0.0
    tot_qc = sum(m["qc_total"] for m in members)

    prev_tot = sum(m["total_approved"] for m in prev_members) if prev_members else 0.0
    if prev_tot > 0:
        diff = tot_approved - prev_tot
        pct = (diff / prev_tot) * 100.0
        tot_sub = f"{'เพิ่มขึ้น' if diff >= 0 else 'ลดลง'} {abs(int(round(diff))):,} จากเดือนก่อน ({abs(pct):.1f}%)"
    else:
        tot_sub = "ยอดอนุมัติรวมทั้งหมดในกลุ่ม"

    slide = prs.slides.add_slide(blank_layout)
    _apply_header(
        slide,
        badge_text=f"ส่วนที่ 5  |  พนักงาน Temp ({group_label})",
        title_text=f"Performance พนักงาน Temp ({group_label}) — {month_th}",
        subtitle_text=f"จำนวนพนักงานในกลุ่ม {n_people} คน  |  ข้อมูลจากชีต 4_กรอก_พนักงาน_Temp",
        footer_text="MLPR Monthly Report  |  พนักงาน Temp (แบ่งกลุ่มตามจำนวนวันทำงาน)",
    )

    # ------------------------------------------------------------------
    # Top KPI Row: 4 Clean Cards (no cluttered corner badges)
    # ------------------------------------------------------------------
    kpis = [
        ("ยอดอนุมัติรวมทั้งกลุ่ม", f"{int(round(tot_approved)):,}", tot_sub, NAVY, WHITE, BORDER, NAVY),
        ("ยอดงานเฉลี่ยต่อวัน (Avg / Day)", f"{avg_day_grp:,.0f}", "รายการต่อวันทำงาน (เฉลี่ยทั้งกลุ่ม)", TEAL, TEAL_BG, TEAL_BORDER, TEAL),
        ("ยอดผิด QC รวม", f"{int(round(tot_qc)):,}", "รายการที่พบข้อผิดพลาด QC", CORAL, CORAL_BG, CORAL_BORDER, CORAL),
        ("จำนวนพนักงานในกลุ่ม", f"{n_people} คน", f"เกณฑ์วันทำงาน: {group_label}", NAVY_LIGHT, BLUE_BG, BORDER, NAVY),
    ]
    cw, cgap, sx = 4.46, 0.24, 0.72
    for i, (lbl, val, sub, acc, bgc, bdr, vc) in enumerate(kpis):
        _add_kpi_card(slide, sx + i * (cw + cgap), 2.34, cw, 1.54, "", lbl, val, sub, acc, bgc, bdr, vc)

    # ------------------------------------------------------------------
    # Middle Body: Left Ranked Bar Chart + Right Detail Table
    # ------------------------------------------------------------------
    body_y, body_h = 4.10, 6.42

    # Left: Chart Card (52%)
    left_w = 9.65
    _add_rect(slide, 0.72, body_y, left_w, body_h, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)
    _add_rect(slide, 0.98, body_y + 0.20, 0.12, 0.34, fill=TEAL, rounded=True, radius=0.45)
    _add_text(slide, 1.20, body_y + 0.16, 8.8, 0.40,
              f"จัดอันดับยอดงานเฉลี่ยต่อวัน — {group_label}",
              size=16, bold=True, color=NAVY)
    if members:
        chart_png = tmp_dir / f"temp_{group_key}_{temp_data['target_month']}.png"
        make_temp_prod_chart(members, avg_day_grp, chart_png)
        slide.shapes.add_picture(str(chart_png), Inches(0.84), Inches(body_y + 0.64), width=Inches(9.38))
    else:
        _add_text(slide, 1.20, body_y + 2.80, 8.6, 0.60,
                  "ไม่มีข้อมูลพนักงานในกลุ่มนี้", size=18, color=TEXT_MUTED, align=PP_ALIGN.CENTER)

    # Right: Clean Table Card (46%)
    rx = 10.62
    right_w = 8.66
    _add_rect(slide, rx, body_y, right_w, body_h, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)
    _add_rect(slide, rx + 0.26, body_y + 0.20, 0.12, 0.34, fill=NAVY, rounded=True, radius=0.45)
    _add_text(slide, rx + 0.48, body_y + 0.16, 7.6, 0.40,
              "ตารางสรุปยอดรายบุคคล", size=16, bold=True, color=NAVY)

    if members:
        n_rows = n_people + 2  # header + members + total
        headers = ["พนักงาน", "วันทำงาน", "รวมอนุมัติ", "เฉลี่ย/วัน", "รวม QC"]
        col_widths = [3.16, 1.10, 1.48, 1.36, 1.08]
        row_h = min(0.46, 5.15 / max(n_rows, 1))
        tbl_h = row_h * n_rows
        fsize_body = 10.2 if n_people <= 10 else 9.2

        tbl_sh = slide.shapes.add_table(
            n_rows, len(headers),
            Inches(rx + 0.24), Inches(body_y + 0.68),
            Inches(sum(col_widths)), Inches(tbl_h),
        )
        tbl = tbl_sh.table
        for ci, cw_i in enumerate(col_widths):
            tbl.columns[ci].width = Inches(cw_i)

        # Header
        for ci, h in enumerate(headers):
            cell = tbl.cell(0, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = NAVY
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = h
            _set_dual_font(r, size=11.0, bold=True, color=WHITE)

        # Rows
        for ri, m in enumerate(members, start=1):
            bg_row = WHITE if ri % 2 == 1 else SAGE_BG
            row_vals = [
                m["full_name"],
                f"{int(round(m['work_days']))}",
                f"{int(round(m['total_approved'])):,}",
                f"{m['avg_day']:,.0f}",
                f"{int(round(m['qc_total'])):,}",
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
                if ci == 4 and m["qc_total"] > 0:
                    col_color = CORAL
                elif ci == 3 and ri == 1:
                    col_color = TEAL
                _set_dual_font(r, size=fsize_body, bold=(ci in (0, 2, 3)), color=col_color)

        # Total / Avg row (leave วันทำงาน blank per user rule!)
        sum_row = n_rows - 1
        sum_vals = [
            f"รวม / เฉลี่ย ({n_people} คน)",
            "",
            f"{int(round(tot_approved)):,}",
            f"{avg_day_grp:,.0f}",
            f"{int(round(tot_qc)):,}",
        ]
        for ci, txt in enumerate(sum_vals):
            cell = tbl.cell(sum_row, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = BLUE_BG
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = txt
            _set_dual_font(r, size=fsize_body, bold=True, color=NAVY)

    _add_text(slide, 16.2, 10.74, 3.05, 0.34, f"Temp | {group_label}",
              size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)
    return slide


def build_temp_overview_slide(
    prs,
    temp_data: dict[str, Any],
    tmp_dir: str | Path,
):
    """Append an executive overview slide summarizing ALL Temp employees before Group 1."""
    tmp_dir = Path(tmp_dir)
    tmp_dir.mkdir(parents=True, exist_ok=True)
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]

    month_th = temp_data["month_th"]
    groups = temp_data["groups"]
    all_cur = [m for k, _ in groups for m in temp_data["current"].get(k, [])]
    all_prev = [m for k, _ in groups for m in temp_data["previous"].get(k, [])]

    total_people = len(all_cur)
    total_approved = sum(m["total_approved"] for m in all_cur)
    total_days = sum(m["work_days"] for m in all_cur)
    avg_day_all = (total_approved / total_days) if total_days > 0 else 0.0
    total_qc = sum(m["qc_total"] for m in all_cur)

    prev_approved = sum(m["total_approved"] for m in all_prev) if all_prev else 0.0
    if prev_approved > 0:
        diff = total_approved - prev_approved
        pct = (diff / prev_approved) * 100.0
        app_sub = f"{'เพิ่มขึ้น' if diff >= 0 else 'ลดลง'} {abs(int(round(diff))):,} จากเดือนก่อน ({abs(pct):.1f}%)"
    else:
        app_sub = "ยอดอนุมัติรวมจากพนักงาน Temp ทุกกลุ่ม"

    prev_people = len(all_prev)
    ppl_sub = f"เดือนก่อน {prev_people} คน ({total_people - prev_people:+d} คน)" if prev_people else "รวมครบทั้ง 3 กลุ่มวันทำงาน"

    prev_qc = sum(m["qc_total"] for m in all_prev) if all_prev else 0.0
    if prev_qc > 0:
        qdiff = total_qc - prev_qc
        qc_sub = f"{'เพิ่มขึ้น' if qdiff >= 0 else 'ลดลง'} {abs(int(round(qdiff))):,} จากเดือนก่อน"
    else:
        qc_sub = "รวมข้อผิดพลาด QC ทุกกลุ่ม"

    slide = prs.slides.add_slide(blank_layout)
    _apply_header(
        slide,
        badge_text="ส่วนที่ 5  |  สรุปภาพรวมพนักงาน Temp",
        title_text=f"สรุปภาพรวมพนักงาน Temp — รายงานประจำเดือน{month_th}",
        subtitle_text=f"ภาพรวมทั้งหมด {total_people} คน แบ่งเป็น 3 กลุ่มวันทำงาน (1–9 วัน, 10–20 วัน, 21 วันขึ้นไป)",
        footer_text="MLPR Monthly Report  |  สรุปภาพรวมพนักงาน Temp",
    )

    # Top KPI Row: 4 Clean Cards (exact requested metrics + avg/day)
    kpis = [
        ("จำนวนพนักงาน Temp ทั้งหมด", f"{total_people} คน", ppl_sub, NAVY_LIGHT, BLUE_BG, BORDER, NAVY),
        ("ยอดอนุมัติรวมทั้งหมด", f"{int(round(total_approved)):,}", app_sub, NAVY, WHITE, BORDER, NAVY),
        ("ยอดงานเฉลี่ยต่อวัน (Avg / Day)", f"{avg_day_all:,.0f}", "รายการต่อวันทำงาน (เฉลี่ยรวม)", TEAL, TEAL_BG, TEAL_BORDER, TEAL),
        ("ยอดผิด QC รวมทั้งหมด", f"{int(round(total_qc)):,}", qc_sub, CORAL, CORAL_BG, CORAL_BORDER, CORAL),
    ]
    cw, cgap, sx = 4.46, 0.24, 0.72
    for i, (lbl, val, sub, acc, bgc, bdr, vc) in enumerate(kpis):
        _add_kpi_card(slide, sx + i * (cw + cgap), 2.34, cw, 1.56, "", lbl, val, sub, acc, bgc, bdr, vc)

    # Middle Row: Two Overview Charts
    group_labels = [lbl for _, lbl in groups]
    headcounts = [len(temp_data["current"].get(k, [])) for k, _ in groups]
    totals = [sum(m["total_approved"] for m in temp_data["current"].get(k, [])) for k, _ in groups]
    avg_days = [
        (sum(m["total_approved"] for m in temp_data["current"].get(k, [])) /
         sum(m["work_days"] for m in temp_data["current"].get(k, [])))
        if sum(m["work_days"] for m in temp_data["current"].get(k, [])) > 0 else 0.0
        for k, _ in groups
    ]
    qcs = [sum(m["qc_total"] for m in temp_data["current"].get(k, [])) for k, _ in groups]

    hc_png, perf_png = make_temp_overview_charts(
        group_labels, headcounts, totals, avg_days,
        tmp_dir / f"temp_ov_hc_{temp_data['target_month']}.png",
        tmp_dir / f"temp_ov_perf_{temp_data['target_month']}.png",
    )

    cy, ch_card = 4.10, 3.85
    # Left: Headcount Donut
    _add_rect(slide, 0.72, cy, 8.20, ch_card, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.06)
    _add_rect(slide, 0.98, cy + 0.18, 0.12, 0.34, fill=NAVY, rounded=True, radius=0.45)
    _add_text(slide, 1.20, cy + 0.14, 7.2, 0.40, "สัดส่วนจำนวนพนักงาน Temp แยกตามกลุ่ม",
              size=15.5, bold=True, color=NAVY)
    slide.shapes.add_picture(str(hc_png), Inches(0.90), Inches(cy + 0.56), height=Inches(3.16))

    # Right: Total Approved & Avg/Day
    _add_rect(slide, 9.20, cy, 10.08, ch_card, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.06)
    _add_rect(slide, 9.46, cy + 0.18, 0.12, 0.34, fill=TEAL, rounded=True, radius=0.45)
    _add_text(slide, 9.68, cy + 0.14, 9.0, 0.40, "เปรียบเทียบยอดอนุมัติรวมและเฉลี่ย/วัน แยกตามกลุ่ม",
              size=15.5, bold=True, color=NAVY)
    slide.shapes.add_picture(str(perf_png), Inches(9.45), Inches(cy + 0.56), height=Inches(3.16))

    # Bottom Row: Clean 3-Group Summary Table
    ty, th_card = 8.15, 2.38
    _add_rect(slide, 0.72, ty, 18.56, th_card, fill=WHITE, line=BORDER, line_pt=1.3, rounded=True, radius=0.05)

    headers = ["กลุ่มวันทำงาน", "จำนวนพนักงาน", "สัดส่วน (%)", "ยอดอนุมัติรวม", "เฉลี่ย/วัน", "ยอดผิด QC รวม"]
    col_widths = [4.20, 2.50, 2.30, 3.20, 2.80, 3.00]
    n_rows = len(groups) + 2
    tbl_sh = slide.shapes.add_table(
        n_rows, len(headers),
        Inches(1.00), Inches(ty + 0.22),
        Inches(sum(col_widths)), Inches(1.92),
    )
    tbl = tbl_sh.table
    for ci, cw_i in enumerate(col_widths):
        tbl.columns[ci].width = Inches(cw_i)

    for ci, h in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = h
        _set_dual_font(r, size=12, bold=True, color=WHITE)

    for ri, (lbl, hc, tot, av, qc) in enumerate(zip(group_labels, headcounts, totals, avg_days, qcs), start=1):
        bg_row = WHITE if ri % 2 == 1 else SAGE_BG
        share = (hc / total_people * 100.0) if total_people > 0 else 0.0
        vals = [lbl, f"{hc} คน", f"{share:.1f}%", f"{int(round(tot)):,}", f"{av:,.0f}", f"{int(round(qc)):,}"]
        for ci, txt in enumerate(vals):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_row
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = txt
            col_color = CORAL if (ci == 5 and qc > 0) else TEXT_DARK
            _set_dual_font(r, size=11.5, bold=(ci in (0, 3, 4)), color=col_color)

    # Grand total row
    sum_vals = ["รวมทั้งหมด (ทุกกลุ่ม)", f"{total_people} คน", "100.0%", f"{int(round(total_approved)):,}", f"{avg_day_all:,.0f}", f"{int(round(total_qc)):,}"]
    for ci, txt in enumerate(sum_vals):
        cell = tbl.cell(n_rows - 1, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = BLUE_BG
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = txt
        _set_dual_font(r, size=11.5, bold=True, color=NAVY)

    _add_text(slide, 16.2, 10.74, 3.05, 0.34, "Temp | ภาพรวม",
              size=11, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)
    return slide
